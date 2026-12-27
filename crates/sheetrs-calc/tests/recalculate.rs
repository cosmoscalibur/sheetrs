//! A recalculation calculates what it has to, in the order it has to.

use std::error::Error as StdError;

use sheetrs_calc::{Clock, Offset, Options, recalculate};
use sheetrs_core::{
    Cell, CellPos, DateSystem, ErrorKind, Formula, FormulaRef, Value, ValueRef, Workbook,
};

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

/// A formula cell that is stale as a reader flags it when it loads a file: its readers keep what
/// they hold.
fn put_loaded(
    sheet: &mut sheetrs_core::SheetBuilder<'_>,
    row: u32,
    col: u32,
    value: f64,
    formula: &str,
) -> Result<(), Box<dyn StdError>> {
    sheet.load_view(
        CellPos { row, col },
        &ValueRef::Number(value),
        Some(FormulaRef::Text(formula)),
        true,
        None,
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

fn after_a_stale_cell() -> Result<(Workbook, sheetrs_calc::Report), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    // `B1` is stale and `C1`, which reads it, keeps the value it holds.
    put_loaded(&mut sheet, 0, 1, -1.0, "A1+1")?;
    put(&mut sheet, 0, 2, Value::Number(-2.0), Some("B1*2"), false)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    Ok((workbook, report))
}

#[test]
fn a_stale_cell_is_calculated() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_stale_cell()?;
    assert_eq!(value_of(&workbook, 0, 1)?, Value::Number(2.0));
    Ok(())
}

#[test]
fn the_reader_of_a_stale_cell_keeps_the_value_it_holds() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_stale_cell()?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Number(-2.0));
    Ok(())
}

#[test]
fn the_report_counts_a_stale_cell_as_the_only_one_calculated() -> Result<(), Box<dyn StdError>> {
    let (_, report) = after_a_stale_cell()?;
    assert_eq!(
        (report.formulas, report.stale, report.calculated),
        (2, 1, 1)
    );
    Ok(())
}

#[test]
fn a_formula_that_reads_only_constants_keeps_its_value() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    // `D1` reads only the constant, and is trusted.
    put(&mut sheet, 0, 3, Value::Number(-4.0), Some("A1+10"), false)?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 3)?, Value::Number(-4.0));
    Ok(())
}

#[test]
fn a_formula_that_reads_only_constants_is_not_calculated_again() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    put(&mut sheet, 0, 3, Value::Number(-4.0), Some("A1+10"), false)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(report.calculated, 0);
    Ok(())
}

/// `E1` is volatile and the formulas that read it, directly or through others, are calculated in turn, in the
/// reverse order of the columns.
fn after_a_volatile_cell() -> Result<(Workbook, sheetrs_calc::Report), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 4, Value::Number(-5.0), Some("NOW()"), false)?;
    put(&mut sheet, 0, 5, Value::Number(-6.0), Some("E1+1"), false)?;
    put(&mut sheet, 0, 6, Value::Number(-7.0), Some("F1+100"), false)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    Ok((workbook, report))
}

#[test]
fn a_volatile_cell_is_calculated_again() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_volatile_cell()?;
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Number(46_000.5));
    Ok(())
}

#[test]
fn the_readers_of_a_volatile_cell_are_calculated_again() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_volatile_cell()?;
    assert_eq!(value_of(&workbook, 0, 5)?, Value::Number(46_001.5));
    assert_eq!(value_of(&workbook, 0, 6)?, Value::Number(46_101.5));
    Ok(())
}

#[test]
fn the_report_counts_a_volatile_cell_and_its_readers_as_calculated() -> Result<(), Box<dyn StdError>>
{
    let (_, report) = after_a_volatile_cell()?;
    assert_eq!(
        (report.formulas, report.stale, report.calculated),
        (3, 0, 3)
    );
    Ok(())
}

fn after_a_flagged_cell() -> Result<(Workbook, sheetrs_calc::Report), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    // `B1` is flagged stale, as an operation does, and the formulas that read it, directly or
    // through others, are calculated again; `E1` reads nothing flagged and keeps its value.
    put(&mut sheet, 0, 1, Value::Number(-1.0), Some("A1+1"), true)?;
    put(&mut sheet, 0, 2, Value::Number(-2.0), Some("B1*2"), false)?;
    put(&mut sheet, 0, 3, Value::Number(-3.0), Some("C1+1"), false)?;
    put(&mut sheet, 0, 4, Value::Number(-4.0), Some("A1+10"), false)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    Ok((workbook, report))
}

#[test]
fn the_readers_of_a_flagged_cell_are_calculated_again() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_flagged_cell()?;
    assert_eq!(
        value_of(&workbook, 0, 2)?,
        Value::Number(4.0),
        "a direct reader"
    );
    assert_eq!(
        value_of(&workbook, 0, 3)?,
        Value::Number(5.0),
        "a reader of a reader"
    );
    Ok(())
}

#[test]
fn a_flagged_cell_is_calculated_again() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_flagged_cell()?;
    assert_eq!(value_of(&workbook, 0, 1)?, Value::Number(2.0));
    Ok(())
}

#[test]
fn a_formula_that_reads_nothing_flagged_keeps_its_value() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_flagged_cell()?;
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Number(-4.0));
    Ok(())
}

#[test]
fn the_report_counts_a_flagged_cell_and_its_readers_as_calculated() -> Result<(), Box<dyn StdError>>
{
    let (_, report) = after_a_flagged_cell()?;
    assert_eq!(report.calculated, 3);
    Ok(())
}

#[test]
fn a_range_is_read_after_the_formulas_of_its_cells() -> Result<(), Box<dyn StdError>> {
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

fn after_circular_formulas() -> Result<(Workbook, sheetrs_calc::Report), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Empty, Some("B1+1"), true)?;
    put(&mut sheet, 0, 1, Value::Empty, Some("A1+1"), true)?;
    put(&mut sheet, 0, 2, Value::Empty, Some("C1+1"), true)?;
    put(&mut sheet, 0, 3, Value::Empty, Some("A1+1"), true)?;
    put(&mut sheet, 0, 4, Value::Empty, Some("1+1"), true)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    Ok((workbook, report))
}

#[test]
fn formulas_that_read_each_other_give_err_522() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_circular_formulas()?;
    let circular = Value::Error(ErrorKind::Other("Err:522".into()));
    for col in 0..3 {
        assert_eq!(value_of(&workbook, 0, col)?, circular);
    }
    Ok(())
}

#[test]
fn a_formula_that_reads_a_circular_reference_gives_err_522() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_circular_formulas()?;
    assert_eq!(
        value_of(&workbook, 0, 3)?,
        Value::Error(ErrorKind::Other("Err:522".into()))
    );
    Ok(())
}

#[test]
fn a_formula_that_reads_no_circular_reference_gives_a_number() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_circular_formulas()?;
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Number(2.0));
    Ok(())
}

#[test]
fn the_report_counts_the_formulas_that_read_each_other_as_circular() -> Result<(), Box<dyn StdError>>
{
    let (_, report) = after_circular_formulas()?;
    assert_eq!(report.circular, 3);
    Ok(())
}

#[test]
fn a_text_that_cannot_be_read_keeps_its_cached_value() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.add_numbered_external_link(1, "ext.xlsx");
    let mut sheet = workbook.sheet_builder("S1");
    put(
        &mut sheet,
        0,
        0,
        Value::Number(5.0),
        Some("[1]Ext!total"),
        true,
    )?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 0)?, Value::Number(5.0));
    Ok(())
}

#[test]
fn a_text_that_cannot_be_read_is_counted_as_unread() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.add_numbered_external_link(1, "ext.xlsx");
    let mut sheet = workbook.sheet_builder("S1");
    put(
        &mut sheet,
        0,
        0,
        Value::Number(5.0),
        Some("[1]Ext!total"),
        true,
    )?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(report.unread, 1);
    Ok(())
}

#[test]
fn a_chain_of_a_hundred_thousand_formulas_calculates() -> Result<(), Box<dyn StdError>> {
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

fn after_a_branch_not_taken() -> Result<(Workbook, sheetrs_calc::Report), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Empty, Some("IF(1,5,B1)"), true)?;
    put(&mut sheet, 0, 1, Value::Empty, Some("A1+1"), true)?;
    sheet.finish();
    let report = recalculate(&mut workbook, OPTIONS)?;
    Ok((workbook, report))
}

#[test]
fn a_branch_that_reads_its_own_cell_and_is_not_taken_gives_the_branch_that_is()
-> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_branch_not_taken()?;
    assert_eq!(value_of(&workbook, 0, 0)?, Value::Number(5.0));
    Ok(())
}

#[test]
fn a_reader_of_a_branch_that_is_taken_reads_its_value() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_branch_not_taken()?;
    assert_eq!(value_of(&workbook, 0, 1)?, Value::Number(6.0));
    Ok(())
}

#[test]
fn a_branch_that_reads_its_own_cell_and_is_not_taken_is_not_circular()
-> Result<(), Box<dyn StdError>> {
    let (_, report) = after_a_branch_not_taken()?;
    assert_eq!(report.circular, 0);
    Ok(())
}

#[test]
fn formulas_that_read_each_other_are_calculated_again_when_stale() -> Result<(), Box<dyn StdError>>
{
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

fn after_a_stale_cell_loaded() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    // `B1` is stale as a file leaves it; `C1` is a number that reads it and keeps its value; `D1`
    // is a text that reads `C1`, and keeps what it cached too.
    put_loaded(&mut sheet, 0, 1, -1.0, "A1+1")?;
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
    // `F1` is a text that reads no stale formula, and keeps what it cached.
    put(
        &mut sheet,
        0,
        5,
        Value::Text("old".into()),
        Some("A1&\"y\""),
        false,
    )?;
    // `G1` is a text that reads the stale formula directly, and keeps what it cached.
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
    Ok(workbook)
}

#[test]
fn a_stale_cell_loaded_from_a_file_is_calculated() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_of(&after_a_stale_cell_loaded()?, 0, 1)?,
        Value::Number(2.0)
    );
    Ok(())
}

#[test]
fn the_number_readers_of_a_stale_cell_loaded_from_a_file_keep_their_value()
-> Result<(), Box<dyn StdError>> {
    let workbook = after_a_stale_cell_loaded()?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Number(-2.0));
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Number(99.0));
    Ok(())
}

#[test]
fn the_text_readers_of_a_stale_cell_loaded_from_a_file_keep_their_text()
-> Result<(), Box<dyn StdError>> {
    let workbook = after_a_stale_cell_loaded()?;
    assert_eq!(value_of(&workbook, 0, 3)?, Value::Text("old".into()));
    assert_eq!(value_of(&workbook, 0, 6)?, Value::Text("old".into()));
    Ok(())
}

#[test]
fn a_text_that_reads_no_stale_formula_keeps_its_text() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_of(&after_a_stale_cell_loaded()?, 0, 5)?,
        Value::Text("old".into())
    );
    Ok(())
}

#[test]
fn the_readers_of_a_loop_are_calculated_again() -> Result<(), Box<dyn StdError>> {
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
fn a_volatile_cell_reaches_the_readers_of_the_stale_cell_that_reads_it()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    // `C1` is stale and reads `NOW()` in `D1`, `E1` reads `C1`.
    put(&mut sheet, 0, 2, Value::Number(-1.0), Some("D1+1"), true)?;
    put(&mut sheet, 0, 3, Value::Number(-1.0), Some("NOW()"), false)?;
    put(&mut sheet, 0, 4, Value::Number(-1.0), Some("C1+1"), false)?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Number(46_002.5));
    Ok(())
}

#[test]
fn the_reader_of_a_cell_that_reads_itself_is_a_circular_error() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(5.0), Some("A1"), false)?;
    put(&mut sheet, 0, 1, Value::Number(-1.0), Some("A1+1"), false)?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(
        value_of(&workbook, 0, 1)?,
        Value::Error(ErrorKind::Other("Err:522".into()))
    );
    Ok(())
}

#[test]
fn a_formula_that_reads_a_name_is_calculated_after_the_cell_the_name_points_at()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.define_name(sheetrs_core::NamedExpression {
        name: "Base".to_owned(),
        scope: None,
        expression: "S1!$A$2".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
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
fn a_range_of_sheets_is_read_after_the_formulas_of_its_cells() -> Result<(), Box<dyn StdError>> {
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

fn after_array_formulas() -> Result<Workbook, Box<dyn StdError>> {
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
    Ok(workbook)
}

#[test]
fn an_array_formula_fills_each_cell_of_its_area() -> Result<(), Box<dyn StdError>> {
    let workbook = after_array_formulas()?;
    for (row, expected) in [
        (0, Value::Number(2.0)),
        (1, Value::Number(4.0)),
        (2, Value::Number(6.0)),
    ] {
        assert_eq!(value_of(&workbook, row, 2)?, expected);
    }
    Ok(())
}

#[test]
fn an_array_formula_with_a_result_smaller_than_its_area_leaves_na() -> Result<(), Box<dyn StdError>>
{
    assert_eq!(
        value_of(&after_array_formulas()?, 3, 2)?,
        Value::Error(ErrorKind::Na)
    );
    Ok(())
}

#[test]
fn an_array_formula_with_a_single_value_puts_it_in_every_cell() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_of(&after_array_formulas()?, 1, 4)?,
        Value::Number(7.0)
    );
    Ok(())
}

fn formula_texts_of_an_array() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(1.0), None, false)?;
    sheet.fill_array(
        CellPos { row: 0, col: 2 },
        CellPos { row: 1, col: 2 },
        "A1*2",
    )?;
    put(&mut sheet, 0, 4, Value::Empty, Some("A1+1"), true)?;
    for (row, text) in [
        (0, "_xlfn.FORMULATEXT(C1)"),
        (1, "_xlfn.FORMULATEXT(C2)"),
        (2, "_xlfn.FORMULATEXT(E1)"),
    ] {
        put(&mut sheet, row, 5, Value::Empty, Some(text), true)?;
    }
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    Ok(workbook)
}

#[test]
fn the_first_cell_of_an_array_formula_reads_its_formula_in_braces() -> Result<(), Box<dyn StdError>>
{
    assert_eq!(
        value_of(&formula_texts_of_an_array()?, 0, 5)?,
        Value::Text("{=A1*2}".into())
    );
    Ok(())
}

#[test]
fn another_cell_of_an_array_formula_reads_its_formula_in_braces() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_of(&formula_texts_of_an_array()?, 1, 5)?,
        Value::Text("{=A1*2}".into())
    );
    Ok(())
}

#[test]
fn a_cell_that_is_no_array_formula_reads_its_formula_without_braces()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_of(&formula_texts_of_an_array()?, 2, 5)?,
        Value::Text("=A1+1".into())
    );
    Ok(())
}

/// The arrays `A1:A3*2` in C1, E1 and G1: the first and the second are dynamic, and a constant is in the cell
/// below the first and the third.
fn after_blocked_spills() -> Result<Workbook, Box<dyn StdError>> {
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
    Ok(workbook)
}

#[test]
fn a_dynamic_array_with_a_constant_below_it_is_a_blocked_spill() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_of(&after_blocked_spills()?, 0, 2)?,
        Value::Error(ErrorKind::Other("#SPILL!".into()))
    );
    Ok(())
}

#[test]
fn a_dynamic_array_with_nothing_next_to_it_gives_its_first_value() -> Result<(), Box<dyn StdError>>
{
    assert_eq!(
        value_of(&after_blocked_spills()?, 0, 4)?,
        Value::Number(2.0)
    );
    Ok(())
}

#[test]
fn an_array_that_is_not_dynamic_with_a_constant_below_it_gives_its_first_value()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_of(&after_blocked_spills()?, 0, 6)?,
        Value::Number(2.0)
    );
    Ok(())
}

/// The values of the dynamic arrays `ROW(A1:A3)` anchored at `rows` and `COLUMN(A1:C1)` anchored at `columns`, as
/// (row, column) of their anchors.
fn spills(rows: &[(u32, u32)], columns: &[(u32, u32)]) -> Result<Vec<Value>, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (anchor, formula) in rows
        .iter()
        .map(|at| (at, "ROW(A1:A3)"))
        .chain(columns.iter().map(|at| (at, "COLUMN(A1:C1)")))
    {
        let anchor = CellPos {
            row: anchor.0,
            col: anchor.1,
        };
        sheet.fill_array(anchor, anchor, formula)?;
        sheet.mark_dynamic_array(anchor);
    }
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    rows.iter()
        .chain(columns)
        .map(|at| value_of(&workbook, at.0, at.1))
        .collect()
}

#[test]
fn a_spill_that_fits_in_the_last_rows_is_calculated() -> Result<(), Box<dyn StdError>> {
    assert_eq!(spills(&[(1_048_573, 0)], &[])?, [Value::Number(1.0)]);
    Ok(())
}

#[test]
fn a_spill_past_the_last_row_is_an_error() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        spills(&[(1_048_574, 2)], &[])?,
        [Value::Error(ErrorKind::Other("#SPILL!".into()))]
    );
    Ok(())
}

#[test]
fn a_spill_that_fits_in_the_last_columns_is_calculated() -> Result<(), Box<dyn StdError>> {
    assert_eq!(spills(&[], &[(2, 16_381)])?, [Value::Number(1.0)]);
    Ok(())
}

#[test]
fn a_spill_past_the_last_column_is_an_error() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        spills(&[], &[(0, 16_383)])?,
        [Value::Error(ErrorKind::Other("#SPILL!".into()))]
    );
    Ok(())
}

#[test]
fn a_sum_carries_the_rounding_of_each_addition() -> Result<(), Box<dyn StdError>> {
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
fn an_empty_cell_of_an_array_reads_zero() -> Result<(), Box<dyn StdError>> {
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
fn concatenate_cuts_a_range_outside_an_array_to_the_cell_of_the_row_of_the_formula()
-> Result<(), Box<dyn StdError>> {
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
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Text("x".into()));
    Ok(())
}

#[test]
fn concatenate_maps_over_a_range_where_an_array_is_calculated() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Text("x".into()), None, false)?;
    put(&mut sheet, 2, 0, Value::Text("y".into()), None, false)?;
    sheet.fill_array(
        CellPos { row: 0, col: 4 },
        CellPos { row: 0, col: 4 },
        "OR(CONCATENATE(A1:A3)<>\"\")",
    )?;
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    assert_eq!(value_of(&workbook, 0, 4)?, Value::Bool(true));
    Ok(())
}

#[test]
fn concatenate_maps_over_a_range_where_a_sumproduct_is_calculated() -> Result<(), Box<dyn StdError>>
{
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Text("x".into()), None, false)?;
    put(&mut sheet, 2, 0, Value::Text("y".into()), None, false)?;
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
    assert_eq!(value_of(&workbook, 0, 6)?, Value::Number(2.0));
    Ok(())
}

/// A workbook where `B1` reads the empty `A1`, and the formulas in `formulas` read `B1`, from column `C`.
fn after_reading_an_empty_cell(formulas: &[String]) -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 1, Value::Empty, Some("A1"), true)?;
    for (column, formula) in (2..).zip(formulas) {
        put(&mut sheet, 0, column, Value::Empty, Some(formula), true)?;
    }
    sheet.finish();
    recalculate(&mut workbook, OPTIONS)?;
    Ok(workbook)
}

#[test]
fn a_cell_that_reads_an_empty_cell_is_zero() -> Result<(), Box<dyn StdError>> {
    let workbook = after_reading_an_empty_cell(&[])?;
    assert_eq!(value_of(&workbook, 0, 1)?, Value::Number(0.0));
    Ok(())
}

fn after_reading_an_empty_cell_with(text: &str) -> Result<Workbook, Box<dyn StdError>> {
    after_reading_an_empty_cell(&[text.to_owned()])
}

#[test]
fn an_empty_cell_compares_as_not_different_from_an_empty_text_after_it_gave_a_value()
-> Result<(), Box<dyn StdError>> {
    let workbook = after_reading_an_empty_cell_with("B1<>\"\"")?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Bool(false));
    Ok(())
}

#[test]
fn an_empty_cell_is_not_a_number_after_it_gave_a_value() -> Result<(), Box<dyn StdError>> {
    let workbook = after_reading_an_empty_cell_with("ISNUMBER(B1)")?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Bool(false));
    Ok(())
}

#[test]
fn an_empty_cell_joins_a_text_as_a_zero_after_it_gave_a_value() -> Result<(), Box<dyn StdError>> {
    let workbook = after_reading_an_empty_cell_with("B1&\"x\"")?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Text("0x".into()));
    Ok(())
}

#[test]
fn an_empty_cell_has_the_length_of_a_zero_after_it_gave_a_value() -> Result<(), Box<dyn StdError>> {
    let workbook = after_reading_an_empty_cell_with("LEN(B1)")?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Number(1.0));
    Ok(())
}

#[test]
fn a_criterion_of_countif_takes_what_an_empty_cell_gave_as_a_value() -> Result<(), Box<dyn StdError>>
{
    let formulas: Vec<String> = ["=0", "<1", "<>0", ""]
        .iter()
        .map(|criterion| format!("COUNTIF(B1,\"{criterion}\")"))
        .collect();
    let workbook = after_reading_an_empty_cell(&formulas)?;
    for (column, counted) in [(2, 1.0), (3, 1.0), (4, 0.0), (5, 0.0)] {
        assert_eq!(value_of(&workbook, 0, column)?, Value::Number(counted));
    }
    Ok(())
}

fn after_lookups_that_find_their_value()
-> Result<(Workbook, sheetrs_calc::Report), Box<dyn StdError>> {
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
    Ok((workbook, report))
}

#[test]
fn a_lookup_that_finds_its_value_does_not_read_the_cells_after_it() -> Result<(), Box<dyn StdError>>
{
    let (workbook, _) = after_lookups_that_find_their_value()?;
    assert_eq!(value_of(&workbook, 0, 0)?, Value::Number(1.0));
    Ok(())
}

#[test]
fn a_cell_after_the_value_that_a_lookup_finds_reads_the_lookup() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_lookups_that_find_their_value()?;
    assert_eq!(value_of(&workbook, 1, 2)?, Value::Number(2.0));
    Ok(())
}

#[test]
fn a_lookup_that_finds_its_value_before_the_cell_that_reads_it_gives_its_position()
-> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_lookups_that_find_their_value()?;
    assert_eq!(value_of(&workbook, 3, 0)?, Value::Number(1.0));
    Ok(())
}

#[test]
fn a_lookup_that_finds_its_value_before_the_cell_that_reads_it_is_no_circular_reference()
-> Result<(), Box<dyn StdError>> {
    let (_, report) = after_lookups_that_find_their_value()?;
    assert_eq!(report.circular, 0);
    Ok(())
}

fn after_a_conditional_sum() -> Result<(Workbook, sheetrs_calc::Report), Box<dyn StdError>> {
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
    Ok((workbook, report))
}

#[test]
fn a_conditional_sum_gives_the_cells_it_picks() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_conditional_sum()?;
    assert_eq!(value_of(&workbook, 0, 2)?, Value::Number(10.0));
    Ok(())
}

#[test]
fn a_cell_that_reads_a_conditional_sum_and_is_not_picked_is_calculated()
-> Result<(), Box<dyn StdError>> {
    let (workbook, _) = after_a_conditional_sum()?;
    assert_eq!(value_of(&workbook, 2, 1)?, Value::Number(11.0));
    Ok(())
}

#[test]
fn a_conditional_sum_that_does_not_pick_a_cell_that_reads_it_is_not_circular()
-> Result<(), Box<dyn StdError>> {
    let (_, report) = after_a_conditional_sum()?;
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
fn line_breaks_are_lost_in_a_cell_and_kept_in_a_range() -> Result<(), Box<dyn StdError>> {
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
fn utc_clock_is_the_system_time() -> Result<(), Box<dyn StdError>> {
    // The serial is between the system time before the call and after it, of each date system.
    for (date_system, zero_to_epoch) in [
        (DateSystem::Date1900, 25_569.0),
        (DateSystem::Date1904, 24_107.0),
        (DateSystem::Custom { zero: -40_000 }, 40_000.0),
    ] {
        let before = epoch_days_now()? + zero_to_epoch;
        let got = at_clock(date_system, Clock::Utc, "NOW()")??;
        let after = epoch_days_now()? + zero_to_epoch;
        assert!(
            before - 1e-9 <= got && got <= after + 1e-9,
            "{date_system:?}"
        );
    }
    Ok(())
}

/// The zones that `local_clock_is_the_system_time_in_the_zone_of_the_system` runs in, with their offset from UTC in
/// hours: a fraction of an hour, and an offset that puts the local day ahead of the day in UTC for most of the day.
#[cfg(not(target_family = "wasm"))]
const ZONES: &[(&str, f64)] = &[("Asia/Kolkata", 5.5), ("Pacific/Kiritimati", 14.0)];

/// The local clock is the time of the system in the zone that `TZ` names: the test runs again in a process whose `TZ`
/// is each of `ZONES`, where it reads the offset it was given.
#[cfg(not(target_family = "wasm"))]
#[test]
fn local_clock_is_the_system_time_in_the_zone_of_the_system() -> Result<(), Box<dyn StdError>> {
    if let Ok(hours) = std::env::var("SHEETRS_ZONE_HOURS") {
        let hours: f64 = hours.parse()?;
        let local = at_clock(DateSystem::Date1900, Clock::Local, "NOW()")??;
        let utc = at_clock(DateSystem::Date1900, Clock::Utc, "NOW()")??;
        assert!(
            (local - utc - hours / 24.0).abs() < 1e-3,
            "local {local}, UTC {utc}, hours {hours}"
        );
        return Ok(());
    }
    for (zone, hours) in ZONES {
        let output = std::process::Command::new(std::env::current_exe()?)
            .args([
                "--exact",
                "local_clock_is_the_system_time_in_the_zone_of_the_system",
            ])
            .env("TZ", zone)
            .env("SHEETRS_ZONE_HOURS", hours.to_string())
            .output()?;
        let stdout = String::from_utf8_lossy(&output.stdout);
        // The process that ran no test (the name changed) exits with success too.
        assert!(
            output.status.success() && stdout.contains("1 passed"),
            "{zone}: {stdout}"
        );
    }
    Ok(())
}

/// A clock at an offset from UTC is the system time in UTC plus that offset.
#[test]
fn offset_clock_is_the_system_time_in_utc_plus_the_offset() -> Result<(), Box<dyn StdError>> {
    for (minutes, hours) in [(330, 5.5), (-180, -3.0), (0, 0.0)] {
        let clock = Clock::Offset(Offset::from_minutes(minutes).ok_or("an offset")?);
        let offset = at_clock(DateSystem::Date1900, clock, "NOW()")??;
        let utc = at_clock(DateSystem::Date1900, Clock::Utc, "NOW()")??;
        assert!(
            (offset - utc - hours / 24.0).abs() < 1e-3,
            "offset {offset}, UTC {utc}, hours {hours}"
        );
    }
    Ok(())
}

/// An offset is under a day, east or west, which is what `+hh:mm` can write.
#[test]
fn an_offset_is_under_a_day() {
    for minutes in [0, 1, -1, 1_439, -1_439] {
        assert_eq!(
            Offset::from_minutes(minutes).map(Offset::minutes),
            Some(minutes)
        );
    }
}

#[test]
fn an_offset_of_a_day_or_more_is_refused() {
    for minutes in [1_440, -1_440, i16::MAX, i16::MIN] {
        assert_eq!(Offset::from_minutes(minutes), None, "{minutes}");
    }
}

/// A platform with a zone of the system reads the local clock without a warning.
#[cfg(not(target_family = "wasm"))]
#[test]
fn local_clock_gives_no_warning_where_the_system_has_a_zone() -> Result<(), Box<dyn StdError>> {
    let report = report_at_clock(Clock::Local, "NOW()")?;
    assert!(report.warnings.is_empty(), "{:?}", report.warnings);
    Ok(())
}

/// A WebAssembly target has no zone of the system: the local clock reads UTC.
#[cfg(target_family = "wasm")]
#[test]
fn local_clock_reads_utc_on_webassembly() -> Result<(), Box<dyn StdError>> {
    let local = at_clock(DateSystem::Date1900, Clock::Local, "NOW()")??;
    let utc = at_clock(DateSystem::Date1900, Clock::Utc, "NOW()")??;
    assert!((local - utc).abs() < 1e-3, "local {local}, UTC {utc}");
    Ok(())
}

/// The report of the calculation says once, when `NOW` or `TODAY` read the local clock, that it read UTC.
#[cfg(target_family = "wasm")]
#[test]
fn local_clock_warns_once_on_webassembly() -> Result<(), Box<dyn StdError>> {
    let report = report_at_clock(Clock::Local, "NOW()+TODAY()")?;
    assert_eq!(report.warnings.len(), 1, "{:?}", report.warnings);
    Ok(())
}

/// The warning of the local clock names it.
#[cfg(target_family = "wasm")]
#[test]
fn the_warning_of_the_local_clock_on_webassembly_names_the_local_clock()
-> Result<(), Box<dyn StdError>> {
    let report = report_at_clock(Clock::Local, "NOW()+TODAY()")?;
    assert!(
        report
            .warnings
            .first()
            .is_some_and(|warning| warning.contains("local")),
        "{:?}",
        report.warnings
    );
    Ok(())
}

/// A calculation that reads no clock says nothing about the local clock.
#[cfg(target_family = "wasm")]
#[test]
fn a_calculation_that_reads_no_clock_does_not_warn_on_webassembly() -> Result<(), Box<dyn StdError>>
{
    let report = report_at_clock(Clock::Local, "1+1")?;
    assert_eq!(report.warnings, Vec::<String>::new());
    Ok(())
}

/// The UTC clock needs no zone, so it does not warn.
#[cfg(target_family = "wasm")]
#[test]
fn utc_clock_does_not_warn_on_webassembly() -> Result<(), Box<dyn StdError>> {
    let report = report_at_clock(Clock::Utc, "NOW()")?;
    assert_eq!(report.warnings, Vec::<String>::new());
    Ok(())
}

/// The report of the calculation of a workbook whose only formula is `formula`, with the clock `now`.
fn report_at_clock(now: Clock, formula: &str) -> Result<sheetrs_calc::Report, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Empty, Some(formula), true)?;
    sheet.finish();
    Ok(recalculate(&mut workbook, Options { now, all: false })?)
}

/// The values of `count` formulas `formula` in a column, calculated with the clock `now`.
fn column_at_clock(now: Clock, formula: &str, count: u32) -> Result<Vec<f64>, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for row in 0..count {
        put(&mut sheet, row, 0, Value::Empty, Some(formula), true)?;
    }
    sheet.finish();
    recalculate(&mut workbook, Options { now, all: false })?;
    (0..count)
        .map(|row| match value_of(&workbook, row, 0)? {
            Value::Number(serial) => Ok(serial),
            other => Err(format!("{other:?}").into()),
        })
        .collect()
}

/// `NOW` reads the system clock in each call, so the calls of one calculation do not give one moment.
#[test]
fn each_call_of_now_reads_the_system_clock() -> Result<(), Box<dyn StdError>> {
    let hour = Clock::Offset(Offset::from_minutes(60).ok_or("an offset")?);
    for clock in [Clock::Utc, Clock::Local, hour] {
        let calls = column_at_clock(clock, "NOW()", 5_000)?;
        let earliest = calls.iter().copied().fold(f64::INFINITY, f64::min);
        let latest = calls.iter().copied().fold(f64::NEG_INFINITY, f64::max);
        assert!(earliest < latest, "{clock:?}: every call gave {earliest}");
    }
    Ok(())
}

/// The calls of `NOW` and `TODAY` inside one formula read the clock apart, as the oracle does (`oracle_clock`), and the
/// comparison of two readings is the one of any two numbers, which takes them as equal when they differ by the last
/// bits.
/// The value of the only formula of a workbook, `formula`, calculated with the clock `clock`.
fn value_at_clock(formula: &str, clock: Clock) -> Result<Value, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Empty, Some(formula), true)?;
    sheet.finish();
    recalculate(
        &mut workbook,
        Options {
            now: clock,
            all: false,
        },
    )?;
    value_of(&workbook, 0, 0)
}

#[test]
fn two_calls_in_one_formula_compare_equal() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_at_clock("NOW()=NOW()", Clock::Utc)?,
        Value::Bool(true)
    );
    assert_eq!(
        value_at_clock("TODAY()=TODAY()", Clock::Utc)?,
        Value::Bool(true)
    );
    Ok(())
}

#[test]
fn two_calls_of_now_in_one_formula_are_two_readings_under_a_second_apart()
-> Result<(), Box<dyn StdError>> {
    let Value::Number(apart) = value_at_clock("NOW()-NOW()", Clock::Utc)? else {
        return Err("not a number".into());
    };
    // Under a second, which is 1.2e-5 of a day.
    assert!(apart.abs() < 1.2e-5, "{apart}");
    Ok(())
}

#[test]
fn two_calls_of_now_at_a_given_moment_are_the_same_moment() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_at_clock("NOW()-NOW()", Clock::Fixed(46_000.5))?,
        Value::Number(0.0)
    );
    Ok(())
}

/// A moment that is given is the value of every call of `NOW`.
#[test]
fn every_call_of_now_gives_the_moment_that_is_given() -> Result<(), Box<dyn StdError>> {
    assert!(
        column_at_clock(Clock::Fixed(46_000.75), "NOW()", 2_000)?
            .iter()
            .all(|serial| serial.to_bits() == 46_000.75_f64.to_bits())
    );
    Ok(())
}

/// The day of a moment that is given is the value of every call of `TODAY`.
#[test]
fn every_call_of_today_gives_the_day_of_the_moment_that_is_given() -> Result<(), Box<dyn StdError>>
{
    assert!(
        column_at_clock(Clock::Fixed(46_000.75), "TODAY()", 2_000)?
            .iter()
            .all(|serial| serial.to_bits() == 46_000.0_f64.to_bits())
    );
    Ok(())
}

/// The value of the only formula of a workbook whose date system is out of reach of the clock, or the error that
/// the calculation gave.
fn out_of_reach_of_the_clock(
    formula: &str,
) -> Result<Result<f64, sheetrs_calc::Error>, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.set_date_system(DateSystem::Custom { zero: i64::MIN });
    let mut sheet = workbook.sheet_builder("S1");
    put(&mut sheet, 0, 0, Value::Number(2.0), Some(formula), false)?;
    sheet.finish();
    let all = Options {
        now: Clock::Utc,
        all: true,
    };
    if let Err(error) = recalculate(&mut workbook, all) {
        return Ok(Err(error));
    }
    match value_of(&workbook, 0, 0)? {
        Value::Number(number) => Ok(Ok(number)),
        other => Err(format!("{other:?}").into()),
    }
}

/// With the date system out of reach of the clock, a calculation of a formula that calls neither `NOW` nor `TODAY` is
/// fine.
#[test]
fn a_formula_that_calls_neither_now_nor_today_does_not_read_the_clock()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(out_of_reach_of_the_clock("1+1")?.ok(), Some(2.0));
    Ok(())
}

/// With the date system out of reach of the clock, a calculation of a formula that calls either `NOW` or `TODAY` is the
/// clock error.
#[test]
fn a_formula_that_calls_now_or_today_reads_the_clock() -> Result<(), Box<dyn StdError>> {
    for formula in ["NOW()", "TODAY()", "1+TODAY()", "IF(FALSE,1,NOW())"] {
        assert!(
            matches!(
                out_of_reach_of_the_clock(formula)?,
                Err(sheetrs_calc::Error::Clock)
            ),
            "{formula}"
        );
    }
    Ok(())
}

#[test]
fn a_subtotal_does_not_read_the_subtotals_in_its_range() -> Result<(), Box<dyn StdError>> {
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
