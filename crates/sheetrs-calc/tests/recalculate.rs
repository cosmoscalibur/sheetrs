//! A recalculation calculates what it has to, in the order it has to.

use std::error::Error as StdError;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, DateSystem, ErrorKind, Formula, Value, ValueRef, Workbook};

const OPTIONS: Options = Options {
    now: Clock::Fixed(46_000.5),
    all: false,
};

fn put(
    sheet: &mut sheetrs_core::SheetBuilder<'_>,
    row: u32,
    col: u32,
    value: Value,
    formula: Option<&str>,
    stale: bool,
) -> Result<(), Box<dyn StdError>> {
    sheet.set(
        CellPos { row, col },
        &Cell {
            value,
            formula: formula.map(|text| Formula::Text(text.to_owned())),
            stale,
        },
    )?;
    Ok(())
}

fn value_of(workbook: &Workbook, row: u32, col: u32) -> Result<Value, Box<dyn StdError>> {
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    let cell = sheet.get(CellPos { row, col }).ok_or("no cell")?;
    Ok(match cell.value {
        ValueRef::Empty => Value::Empty,
        ValueRef::Number(n) => Value::Number(n),
        ValueRef::Bool(b) => Value::Bool(b),
        ValueRef::Text(t) => Value::Text(t.into()),
        ValueRef::Error(kind) => Value::Error(kind),
    })
}

#[test]
fn stale_cells_are_calculated_and_those_that_read_a_volatile_one_with_them()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    // `B1` is stale and `C1`, which reads it, keeps the value it holds.
    put(&mut sheet, 0, 1, Value::Number(-1.0), Some("A1+1"), true)?;
    put(&mut sheet, 0, 2, Value::Number(-2.0), Some("B1*2"), false)?;
    // `D1` reads only the constant, and is trusted.
    put(&mut sheet, 0, 3, Value::Number(-4.0), Some("A1+10"), false)?;
    // `E1` is volatile and the formulas that read it, directly or through others, are calculated
    // in turn, in the reverse order of the columns.
    put(&mut sheet, 0, 4, Value::Number(-5.0), Some("NOW()"), false)?;
    put(&mut sheet, 0, 5, Value::Number(-6.0), Some("E1+1"), false)?;
    put(&mut sheet, 0, 6, Value::Number(-7.0), Some("F1+100"), false)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 1)?, Value::Number(2.0));
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Number(-2.0));
    assert_eq!(value_of(&workbook, 0, 3)?, Value::Number(-4.0));
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Number(46_000.5));
    assert_eq!(value_of(&workbook, 0, 5)?, Value::Number(46_001.5));
    assert_eq!(value_of(&workbook, 0, 6)?, Value::Number(46_101.5));
    assert_eq!(
        (report.formulas, report.stale, report.calculated),
        (6, 1, 4)
    );
    Ok(())
}

#[test]
fn a_range_is_read_after_every_formula_in_it() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    // `A1` reads the range under it, whose cells are calculated in the order of the rows.
    put(&mut sheet, 0, 0, Value::Empty, Some("SUM(A2:A4)"), true)?;
    put(&mut sheet, 1, 0, Value::Empty, Some("A3+1"), true)?;
    put(&mut sheet, 2, 0, Value::Empty, Some("A4+1"), true)?;
    put(&mut sheet, 3, 0, Value::Empty, Some("1"), true)?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 0)?, Value::Number(6.0));
    Ok(())
}

#[test]
fn formulas_that_read_themselves_are_a_circular_reference() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Empty, Some("B1+1"), true)?;
    put(&mut sheet, 0, 1, Value::Empty, Some("A1+1"), true)?;
    put(&mut sheet, 0, 2, Value::Empty, Some("C1+1"), true)?;
    put(&mut sheet, 0, 3, Value::Empty, Some("A1+1"), true)?;
    put(&mut sheet, 0, 4, Value::Empty, Some("1+1"), true)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    let circular = Value::Error(ErrorKind::Other("Err:522".into()));
    for col in 0..3 {
        assert_eq!(value_of(&workbook, 0, col)?, circular);
    }
    // What reads a circular reference is the error, and what does not is a number.
    assert_eq!(value_of(&workbook, 0, 3)?, circular);
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Number(2.0));
    assert_eq!(report.circular, 3);
    Ok(())
}

#[test]
fn a_formula_whose_text_is_not_read_keeps_its_value() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(5.0), Some("1+"), true)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 0)?, Value::Number(5.0));
    assert_eq!(report.unread, 1);
    Ok(())
}

#[test]
fn a_long_chain_of_formulas_is_calculated() -> Result<(), Box<dyn StdError>> {
    let rows: u32 = 100_000;
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    for row in 1..rows {
        put(
            &mut sheet,
            row,
            0,
            Value::Empty,
            Some(&format!("A{row}+1")),
            true,
        )?;
    }
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(
        value_of(&workbook, rows - 1, 0)?,
        Value::Number(f64::from(rows))
    );
    Ok(())
}

#[test]
fn a_branch_that_would_read_itself_and_is_not_taken_is_not_circular()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Empty, Some("IF(1,5,B1)"), true)?;
    put(&mut sheet, 0, 1, Value::Empty, Some("A1+1"), true)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 0)?, Value::Number(5.0));
    assert_eq!(value_of(&workbook, 0, 1)?, Value::Number(6.0));
    assert_eq!(report.circular, 0);
    Ok(())
}

#[test]
fn formulas_that_read_each_other_are_calculated_again_when_one_is_stale()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(
        &mut sheet,
        0,
        0,
        Value::Number(-1.0),
        Some("IF(1,7,B1)"),
        true,
    )?;
    put(&mut sheet, 0, 1, Value::Number(-1.0), Some("A1+1"), true)?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 0)?, Value::Number(7.0));
    assert_eq!(value_of(&workbook, 0, 1)?, Value::Number(8.0));
    Ok(())
}

#[test]
fn a_text_cached_by_a_formula_that_a_stale_one_reaches_is_calculated_and_a_number_is_not()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    // `B1` is stale; `C1` is a number that reads it and keeps its value; `D1` is a text that
    // reads `C1`, so a stale formula reaches it through `C1`, and is calculated from what `C1` holds.
    put(&mut sheet, 0, 1, Value::Number(-1.0), Some("A1+1"), true)?;
    put(&mut sheet, 0, 2, Value::Number(-2.0), Some("B1*2"), false)?;
    put(
        &mut sheet,
        0,
        3,
        Value::Text("old".into()),
        Some("C1&\"x\""),
        false,
    )?;
    put(&mut sheet, 0, 4, Value::Number(99.0), Some("C1+1"), false)?;
    // `F1` is a text that a stale formula does not reach, and keeps what it cached.
    put(
        &mut sheet,
        0,
        5,
        Value::Text("old".into()),
        Some("A1&\"y\""),
        false,
    )?;
    // `G1` is a text that reads the stale formula directly.
    put(
        &mut sheet,
        0,
        6,
        Value::Text("old".into()),
        Some("B1&\"z\""),
        false,
    )?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 1)?, Value::Number(2.0));
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Number(-2.0));
    assert_eq!(value_of(&workbook, 0, 3)?, Value::Text("-2x".into()));
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Number(99.0));
    assert_eq!(value_of(&workbook, 0, 5)?, Value::Text("old".into()));
    assert_eq!(value_of(&workbook, 0, 6)?, Value::Text("2z".into()));
    Ok(())
}

#[test]
fn the_readers_of_a_loop_of_formulas_are_calculated_with_it() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(
        &mut sheet,
        0,
        0,
        Value::Number(-1.0),
        Some("IF(1,7,B1)"),
        false,
    )?;
    put(&mut sheet, 0, 1, Value::Number(-1.0), Some("A1+1"), false)?;
    put(&mut sheet, 0, 2, Value::Number(-1.0), Some("B1+1"), false)?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Number(9.0));
    Ok(())
}

#[test]
fn a_formula_that_reads_itself_and_a_stale_one_that_reads_a_volatile_one_reach_their_readers()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    // `A1` reads itself, `B1` reads it; `C1` is stale and reads `NOW()` in `D1`, `E1` reads `C1`.
    put(&mut sheet, 0, 0, Value::Number(5.0), Some("A1"), false)?;
    put(&mut sheet, 0, 1, Value::Number(-1.0), Some("A1+1"), false)?;
    put(&mut sheet, 0, 2, Value::Number(-1.0), Some("D1+1"), true)?;
    put(&mut sheet, 0, 3, Value::Number(-1.0), Some("NOW()"), false)?;
    put(&mut sheet, 0, 4, Value::Number(-1.0), Some("C1+1"), false)?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_ne!(value_of(&workbook, 0, 1)?, Value::Number(-1.0));
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Number(46_002.5));
    Ok(())
}

#[test]
fn a_formula_that_reads_a_name_reads_what_the_name_stands_for() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.define_name(sheetrs_core::NamedExpression {
        name: "Base".to_owned(),
        scope: None,
        expression: "S1!$A$2".to_owned(),
        hidden: false,
    });
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(-1.0), Some("Base*2"), true)?;
    put(&mut sheet, 1, 0, Value::Number(-1.0), Some("3+4"), true)?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 0)?, Value::Number(14.0));
    Ok(())
}

#[test]
fn a_range_of_sheets_is_read_after_the_formulas_in_it() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut first = workbook.sheet_builder("S1");
    put(
        &mut first,
        0,
        0,
        Value::Number(-1.0),
        Some("SUM(S1:S2!A2)"),
        true,
    )?;
    put(&mut first, 1, 0, Value::Number(1.0), None, false)?;
    first.finish();
    let mut second = workbook.sheet_builder("S2");
    put(&mut second, 1, 0, Value::Number(-1.0), Some("10+10"), true)?;
    second.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 0)?, Value::Number(21.0));
    Ok(())
}

#[test]
fn an_array_formula_gives_each_of_its_cells_an_item() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, number) in [1.0, 2.0, 3.0].into_iter().enumerate() {
        put(
            &mut sheet,
            u32::try_from(row)?,
            0,
            Value::Number(number),
            None,
            false,
        )?;
    }
    sheet.fill_array(
        CellPos { row: 0, col: 2 },
        CellPos { row: 3, col: 2 },
        "A1:A3*2",
    )?;
    sheet.fill_array(CellPos { row: 0, col: 4 }, CellPos { row: 1, col: 4 }, "7")?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    for (row, expected) in [
        (0, Value::Number(2.0)),
        (1, Value::Number(4.0)),
        (2, Value::Number(6.0)),
    ] {
        assert_eq!(value_of(&workbook, row, 2)?, expected);
    }
    // A result smaller than the array leaves `#N/A`, and a single value is in every cell.
    assert_eq!(value_of(&workbook, 3, 2)?, Value::Error(ErrorKind::Na));
    assert_eq!(value_of(&workbook, 1, 4)?, Value::Number(7.0));
    Ok(())
}

#[test]
fn the_formula_of_a_cell_of_an_array_is_written_in_braces() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    sheet.fill_array(
        CellPos { row: 0, col: 2 },
        CellPos { row: 1, col: 2 },
        "A1*2",
    )?;
    put(&mut sheet, 0, 4, Value::Empty, Some("A1+1"), true)?;
    put(
        &mut sheet,
        0,
        5,
        Value::Empty,
        Some("_xlfn.FORMULATEXT(C1)"),
        true,
    )?;
    put(
        &mut sheet,
        1,
        5,
        Value::Empty,
        Some("_xlfn.FORMULATEXT(C2)"),
        true,
    )?;
    put(
        &mut sheet,
        2,
        5,
        Value::Empty,
        Some("_xlfn.FORMULATEXT(E1)"),
        true,
    )?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 5)?, Value::Text("{=A1*2}".into()));
    assert_eq!(value_of(&workbook, 1, 5)?, Value::Text("{=A1*2}".into()));
    assert_eq!(value_of(&workbook, 2, 5)?, Value::Text("=A1+1".into()));
    Ok(())
}

#[test]
fn a_dynamic_array_whose_spill_is_blocked_is_an_error_and_one_that_is_not_marked_is_not()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, number) in [1.0, 2.0, 3.0].into_iter().enumerate() {
        put(
            &mut sheet,
            u32::try_from(row)?,
            0,
            Value::Number(number),
            None,
            false,
        )?;
    }
    // The first array is dynamic and a constant is in the cell below it; the second one is
    // dynamic and nothing is next to it; the third one has the constant but is not dynamic.
    for column in [2_u32, 4, 6] {
        let anchor = CellPos {
            row: 0,
            col: column,
        };
        sheet.fill_array(anchor, anchor, "A1:A3*2")?;
    }
    sheet.mark_dynamic_array(CellPos { row: 0, col: 2 });
    sheet.mark_dynamic_array(CellPos { row: 0, col: 4 });
    put(&mut sheet, 1, 2, Value::Number(5.0), None, false)?;
    put(&mut sheet, 1, 6, Value::Number(5.0), None, false)?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    let spill = Value::Error(ErrorKind::Other("#SPILL!".into()));
    assert_eq!(value_of(&workbook, 0, 2)?, spill);
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Number(2.0));
    assert_eq!(value_of(&workbook, 0, 6)?, Value::Number(2.0));
    Ok(())
}

#[test]
fn the_sums_carry_the_error_of_each_addition_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    // Ten times 0.1 add up to 0.9999999999999999 when each addition rounds on its own.
    for row in 0..10 {
        put(&mut sheet, row, 0, Value::Number(0.1), None, false)?;
        put(&mut sheet, row, 1, Value::Number(1.0), None, false)?;
    }
    let sums = [
        "SUM(A1:A10)",
        "SUMIFS(A1:A10,B1:B10,1)",
        "SUMIF(B1:B10,1,A1:A10)",
        "AVERAGE(A1:A10)",
        "AVERAGEIFS(A1:A10,B1:B10,1)",
        "SUMPRODUCT(A1:A10)",
    ];
    for (row, formula) in sums.into_iter().enumerate() {
        put(
            &mut sheet,
            u32::try_from(row)?,
            3,
            Value::Empty,
            Some(formula),
            true,
        )?;
    }
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    let expected = [1.0, 1.0, 1.0, 0.1, 0.1, 1.0];
    for (row, number) in expected.into_iter().enumerate() {
        assert_eq!(
            value_of(&workbook, u32::try_from(row)?, 3)?,
            Value::Number(number),
            "{}",
            sums[row]
        );
    }
    Ok(())
}

#[test]
fn an_empty_cell_of_an_array_result_is_zero() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Text("x".into()), None, false)?;
    put(&mut sheet, 2, 0, Value::Text("y".into()), None, false)?;
    sheet.fill_array(
        CellPos { row: 0, col: 2 },
        CellPos { row: 2, col: 2 },
        "A1:A3",
    )?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 1, 2)?, Value::Number(0.0));
    Ok(())
}

#[test]
fn concatenate_maps_in_an_array_and_cuts_a_range_outside_it() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Text("x".into()), None, false)?;
    put(&mut sheet, 2, 0, Value::Text("y".into()), None, false)?;
    put(
        &mut sheet,
        0,
        2,
        Value::Empty,
        Some("CONCATENATE(A1:A3)"),
        true,
    )?;
    sheet.fill_array(
        CellPos { row: 0, col: 4 },
        CellPos { row: 0, col: 4 },
        "OR(CONCATENATE(A1:A3)<>\"\")",
    )?;
    put(
        &mut sheet,
        0,
        6,
        Value::Empty,
        Some("SUMPRODUCT(--(CONCATENATE(A1:A3)<>\"\"))"),
        true,
    )?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    // Outside an array a range is cut to the cell of the row of the formula.
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Text("x".into()));
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Bool(true));
    assert_eq!(value_of(&workbook, 0, 6)?, Value::Number(2.0));
    Ok(())
}

#[test]
fn a_formula_that_gives_an_empty_cell_is_empty_for_the_formulas_that_read_it()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 1, Value::Empty, Some("A1"), true)?;
    put(&mut sheet, 0, 2, Value::Empty, Some("B1<>\"\""), true)?;
    put(&mut sheet, 0, 3, Value::Empty, Some("ISNUMBER(B1)"), true)?;
    put(&mut sheet, 0, 4, Value::Empty, Some("B1&\"x\""), true)?;
    put(&mut sheet, 0, 5, Value::Empty, Some("LEN(B1)"), true)?;
    for (column, criterion) in [(6, "=0"), (7, "<1"), (8, "<>0"), (9, "")] {
        let formula = format!("COUNTIF(B1,\"{criterion}\")");
        put(&mut sheet, 0, column, Value::Empty, Some(&formula), true)?;
    }
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Bool(false));
    assert_eq!(value_of(&workbook, 0, 3)?, Value::Bool(false));
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Text("0x".into()));
    assert_eq!(value_of(&workbook, 0, 5)?, Value::Number(1.0));
    for (column, counted) in [(6, 1.0), (7, 1.0), (8, 0.0), (9, 0.0)] {
        assert_eq!(value_of(&workbook, 0, column)?, Value::Number(counted));
    }
    assert_eq!(value_of(&workbook, 0, 1)?, Value::Number(0.0));
    Ok(())
}

#[test]
fn a_lookup_reads_the_cells_until_it_finds_the_value() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    // `A1` looks in the row `A2:C2` for a value that is found in `A2`, and `C2` reads `A1`.
    put(
        &mut sheet,
        0,
        0,
        Value::Empty,
        Some("HLOOKUP(1,A2:C2,1,FALSE)"),
        true,
    )?;
    put(&mut sheet, 1, 0, Value::Number(1.0), None, false)?;
    put(&mut sheet, 1, 1, Value::Number(2.0), None, false)?;
    put(&mut sheet, 1, 2, Value::Empty, Some("A1+1"), true)?;
    // `A4` finds its value in the cells before the one that reads it.
    put(
        &mut sheet,
        3,
        0,
        Value::Empty,
        Some("MATCH(2,B4:D4,0)"),
        true,
    )?;
    put(&mut sheet, 3, 1, Value::Number(2.0), None, false)?;
    put(&mut sheet, 3, 3, Value::Empty, Some("A4+1"), true)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 0)?, Value::Number(1.0));
    assert_eq!(value_of(&workbook, 1, 2)?, Value::Number(2.0));
    assert_eq!(value_of(&workbook, 3, 0)?, Value::Number(1.0));
    assert_eq!(report.circular, 0);
    Ok(())
}

#[test]
fn a_conditional_sum_reads_only_the_cells_that_the_criteria_pick() -> Result<(), Box<dyn StdError>>
{
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    // `C1` sums the cells of `B1:B3` where `A1:A3` is 1, and `B3`, which is not picked, reads `C1`.
    put(
        &mut sheet,
        0,
        2,
        Value::Empty,
        Some("SUMIF(A1:A3,1,B1:B3)"),
        true,
    )?;
    for (row, number) in [1.0, 2.0, 2.0].into_iter().enumerate() {
        put(
            &mut sheet,
            u32::try_from(row)?,
            0,
            Value::Number(number),
            None,
            false,
        )?;
    }
    put(&mut sheet, 0, 1, Value::Number(10.0), None, false)?;
    put(&mut sheet, 1, 1, Value::Number(20.0), None, false)?;
    put(&mut sheet, 2, 1, Value::Empty, Some("C1+1"), true)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Number(10.0));
    assert_eq!(value_of(&workbook, 2, 1)?, Value::Number(11.0));
    assert_eq!(report.circular, 0);
    Ok(())
}

/// What a row of the test of line breaks holds: the text as read, its length, the count of `a?b`
/// matches in the cell, the text with an `x`, a lookup of `ab` that finds nothing, and the lengths
/// of what `TEXTJOIN` and `CONCAT` join.
fn line_break_row(read: &str, length: f64, count: f64) -> [Value; 7] {
    [
        Value::Text(read.into()),
        Value::Number(length),
        Value::Number(count),
        Value::Text(format!("{read}x").into()),
        Value::Bool(false),
        Value::Number(length),
        Value::Number(length),
    ]
}

#[test]
fn a_text_with_line_breaks_read_as_a_cell_loses_them_and_read_in_a_range_keeps_them()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    // By row: a line feed, a carriage return, two line feeds, a trailing and a leading line feed,
    // a tab, and a text that a formula gives with a line feed.
    let texts = ["a\nb", "a\rb", "a\n\nb", "a\n", "\nb", "a\tb"];
    let reads = [
        "A{}",
        "LEN(A{})",
        "COUNTIF(A{0}:A{0},\"a?b\")",
        "A{}&\"x\"",
        "ISNUMBER(MATCH(\"ab\",A{0}:A{0},0))",
        "LEN(_xlfn.TEXTJOIN(\",\",0,A{0}:A{0}))",
        "LEN(_xlfn.CONCAT(A{0}:A{0}))",
    ];
    for row in 0..=texts.len() {
        let number = row + 1;
        let at = u32::try_from(row)?;
        match texts.get(row) {
            Some(text) => put(&mut sheet, at, 0, Value::Text((*text).into()), None, false)?,
            None => put(
                &mut sheet,
                at,
                0,
                Value::Empty,
                Some("\"a\"&CHAR(10)&\"b\""),
                true,
            )?,
        }
        for (column, read) in reads.iter().enumerate() {
            let formula = read
                .replace("{}", &number.to_string())
                .replace("{0}", &number.to_string());
            put(
                &mut sheet,
                at,
                u32::try_from(column + 1)?,
                Value::Empty,
                Some(&formula),
                true,
            )?;
        }
    }
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    let expected = [
        line_break_row("ab", 2.0, 1.0),
        line_break_row("ab", 2.0, 1.0),
        line_break_row("ab", 2.0, 0.0),
        line_break_row("a", 1.0, 0.0),
        line_break_row("b", 1.0, 0.0),
        line_break_row("a\tb", 3.0, 1.0),
        line_break_row("a\nb", 3.0, 1.0),
    ];
    for (row, line) in expected.iter().enumerate() {
        for (column, value) in line.iter().enumerate() {
            assert_eq!(
                &value_of(&workbook, u32::try_from(row)?, u32::try_from(column + 1)?)?,
                value,
                "row {row}, column {column}"
            );
        }
    }
    Ok(())
}

/// What `formula`, written in a cell, gives when the clock is `now`, for a workbook of
/// `date_system`.
fn at_clock(
    date_system: DateSystem,
    now: Clock,
    formula: &str,
) -> Result<Result<f64, sheetrs_calc::Error>, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.set_date_system(date_system);
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Empty, Some(formula), true)?;
    sheet.finish();
    if let Err(error) = recalculate(&mut workbook, Options { now, all: false }) {
        return Ok(Err(error));
    }
    match value_of(&workbook, 0, 0)? {
        Value::Number(serial) => Ok(Ok(serial)),
        other => Err(format!("{other:?}").into()),
    }
}

fn epoch_days_now() -> Result<f64, Box<dyn StdError>> {
    Ok(std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)?
        .as_secs_f64()
        / 86_400.0)
}

#[test]
fn the_clock_of_the_system_is_shown_in_the_time_zone_that_is_set() -> Result<(), Box<dyn StdError>>
{
    // The serial is between the system time before the call and after it, of each date system.
    for (date_system, zero_to_epoch) in [
        (DateSystem::Date1900, 25_569.0),
        (DateSystem::Date1904, 24_107.0),
        (DateSystem::Custom { zero: -40_000 }, 40_000.0),
    ] {
        for offset in [0, -300, 330, 840] {
            let before = epoch_days_now()? + f64::from(offset) / 1_440.0 + zero_to_epoch;
            let got = at_clock(
                date_system,
                Clock::System {
                    utc_offset_minutes: offset,
                },
                "NOW()",
            )??;
            let after = epoch_days_now()? + f64::from(offset) / 1_440.0 + zero_to_epoch;
            assert!(
                before - 1e-9 <= got && got <= after + 1e-9,
                "{date_system:?} {offset}"
            );
        }
    }
    Ok(())
}

#[test]
fn today_changes_day_with_the_time_zone() -> Result<(), Box<dyn StdError>> {
    let today = |offset: i32| {
        at_clock(
            DateSystem::Date1900,
            Clock::System {
                utc_offset_minutes: offset,
            },
            "TODAY()",
        )
    };
    // 24 hours apart is one day apart, whatever the moment of the day.
    let east = today(720)??;
    let west = today(-720)??;
    assert_eq!(east - west, 1.0);
    assert_eq!(east, east.floor());
    Ok(())
}

#[test]
fn a_clock_that_is_not_a_date_of_the_workbook_is_an_error() -> Result<(), Box<dyn StdError>> {
    let result = at_clock(
        DateSystem::Custom { zero: i64::MIN },
        Clock::System {
            utc_offset_minutes: 0,
        },
        "NOW()",
    )?;
    assert!(matches!(result, Err(sheetrs_calc::Error::Clock)));
    Ok(())
}

#[test]
fn a_subtotal_over_a_range_that_holds_it_leaves_itself_out() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    put(&mut sheet, 1, 0, Value::Number(2.0), None, false)?;
    put(
        &mut sheet,
        2,
        0,
        Value::Empty,
        Some("SUBTOTAL(109,A1:A3)"),
        true,
    )?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 2, 0)?, Value::Number(3.0));
    Ok(())
}
