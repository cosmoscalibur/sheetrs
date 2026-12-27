//! The circular references of a workbook, found without calculating it.

use std::error::Error as StdError;

use sheetrs_calc::{Clock, Options, find_circular_references, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, NamedExpression, Value, Workbook};

type TestResult = Result<(), Box<dyn StdError>>;

const ALL: Options = Options {
    now: Clock::Fixed(46_000.5),
    all: true,
};

/// The cell at `row` and `col`.
fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

/// Writes each `(row, col, text)` in `sheet`: a formula, or a number when the text is one.
fn fill(sheet: &mut sheetrs_core::SheetBuilder<'_>, cells: &[(u32, u32, &str)]) -> TestResult {
    for (row, col, text) in cells {
        let cell = match text.parse::<f64>() {
            Ok(number) => Cell {
                value: Value::Number(number),
                formula: None,
                stale: false,
            },
            Err(_) => Cell {
                value: Value::Empty,
                formula: Some(Formula::Text((*text).to_owned())),
                stale: true,
            },
        };
        sheet.set(at(*row, *col), &cell)?;
    }
    Ok(())
}

/// A workbook of one sheet, `S1`, with `cells`.
fn workbook_of(cells: &[(u32, u32, &str)]) -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    fill(&mut sheet, cells)?;
    sheet.finish();
    Ok(workbook)
}

/// The formulas that the calculation finds circular, after the circular references were found.
fn assert_calculation_agrees(workbook: &mut Workbook) -> TestResult {
    let found: Vec<(usize, CellPos)> = find_circular_references(workbook)
        .into_iter()
        .flatten()
        .collect();
    let report = recalculate(workbook, ALL)?;
    for place in &report.circular_at {
        assert!(found.contains(place), "{place:?} is circular: {found:?}");
    }
    Ok(())
}

#[test]
fn circular_references_are_found_with_the_formulas_of_each_loop() -> TestResult {
    let mut workbook = workbook_of(&[
        (0, 0, "B1+1"),
        (0, 1, "A1+1"),
        (0, 2, "C1+1"),
        (0, 3, "A1+1"),
        (0, 4, "1+1"),
        (1, 0, "SUM(A2:A4)"),
        (2, 0, "5"),
    ])?;
    // `D1` reads a loop and is not in it; `A2` reads a range that holds it.
    assert_eq!(
        find_circular_references(&workbook),
        vec![
            vec![(0, at(0, 0)), (0, at(0, 1))],
            vec![(0, at(0, 2))],
            vec![(0, at(1, 0))],
        ]
    );
    assert_calculation_agrees(&mut workbook)
}

#[test]
fn circular_references_are_found_across_sheets() -> TestResult {
    let mut workbook = Workbook::new();
    let mut first = workbook.sheet_builder("S1");
    fill(&mut first, &[(0, 0, "S2!A1*2")])?;
    first.finish();
    let mut second = workbook.sheet_builder("S2");
    fill(&mut second, &[(0, 0, "SUM(S1:S2!A1:A2)")])?;
    second.finish();
    assert_eq!(
        find_circular_references(&workbook),
        vec![vec![(0, at(0, 0)), (1, at(0, 0))]]
    );
    assert_calculation_agrees(&mut workbook)
}

#[test]
fn circular_references_are_found_through_names() -> TestResult {
    let mut workbook = workbook_of(&[(4, 0, "total+1")])?;
    workbook.define_name(NamedExpression {
        name: "total".to_owned(),
        scope: None,
        expression: "S1!$A$5".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    assert_eq!(
        find_circular_references(&workbook),
        vec![vec![(0, at(4, 0))]]
    );
    assert_calculation_agrees(&mut workbook)
}

#[test]
fn circular_references_are_found_through_arrays() -> TestResult {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.fill_array(at(0, 2), at(2, 2), "B1:B3+D2")?;
    fill(&mut sheet, &[(1, 3, "SUM(C1:C3)")])?;
    sheet.finish();
    assert_eq!(
        find_circular_references(&workbook),
        vec![vec![(0, at(0, 2)), (0, at(1, 3))]]
    );
    assert_calculation_agrees(&mut workbook)
}

#[test]
fn a_variable_of_let_is_not_a_circular_reference() -> TestResult {
    let mut workbook = workbook_of(&[(0, 4, "LET(x,E2,x)")])?;
    assert_eq!(
        find_circular_references(&workbook),
        Vec::<Vec<(usize, CellPos)>>::new()
    );
    assert_calculation_agrees(&mut workbook)
}

#[test]
fn a_reader_of_a_place_is_not_a_circular_reference() -> TestResult {
    // `ROW` and `COLUMNS` look at the place of their cells and not at their values.
    let workbook = workbook_of(&[(0, 0, "ROW(A1)+COLUMNS(A1:A2)")])?;
    assert_eq!(
        find_circular_references(&workbook),
        Vec::<Vec<(usize, CellPos)>>::new()
    );
    Ok(())
}

#[test]
fn a_reader_of_a_place_is_not_a_circular_calculation() -> TestResult {
    let mut workbook = workbook_of(&[(0, 0, "ROW(A1)+COLUMNS(A1:A2)")])?;
    let report = recalculate(&mut workbook, ALL)?;
    assert_eq!(report.circular_at, []);
    Ok(())
}

#[test]
fn a_branch_that_is_not_taken_is_a_circular_reference() -> TestResult {
    // The branch of `IF` that reads its own cell is not taken when the formula is calculated, and is
    // read all the same.
    let workbook = workbook_of(&[(0, 1, "IF(1,5,B1)")])?;
    assert_eq!(
        find_circular_references(&workbook),
        vec![vec![(0, at(0, 1))]]
    );
    Ok(())
}

#[test]
fn a_branch_that_is_not_taken_is_not_a_circular_calculation() -> TestResult {
    let mut workbook = workbook_of(&[(0, 1, "IF(1,5,B1)")])?;
    let report = recalculate(&mut workbook, ALL)?;
    assert_eq!(report.circular_at, []);
    Ok(())
}

#[test]
fn a_cell_that_indirect_reads_is_not_a_circular_reference() -> TestResult {
    let workbook = workbook_of(&[(0, 2, "INDIRECT(\"C1\")")])?;
    assert_eq!(
        find_circular_references(&workbook),
        Vec::<Vec<(usize, CellPos)>>::new()
    );
    Ok(())
}

#[test]
fn a_cell_that_indirect_reads_is_a_circular_calculation() -> TestResult {
    let mut workbook = workbook_of(&[(0, 2, "INDIRECT(\"C1\")")])?;
    let report = recalculate(&mut workbook, ALL)?;
    assert_eq!(report.circular_at, vec![(0, at(0, 2))]);
    Ok(())
}

#[test]
fn finding_circular_references_leaves_the_stale_mark_as_it_was() -> TestResult {
    let workbook = workbook_of(&[(0, 0, "A1+1")])?;
    let _ = find_circular_references(&workbook);
    let cell = workbook
        .sheets()
        .next()
        .and_then(|view| view.get(at(0, 0)))
        .ok_or("no cell")?;
    assert!(cell.stale);
    Ok(())
}

#[test]
fn finding_circular_references_leaves_the_value_as_it_was() -> TestResult {
    let workbook = workbook_of(&[(0, 0, "A1+1")])?;
    let _ = find_circular_references(&workbook);
    let cell = workbook
        .sheets()
        .next()
        .and_then(|view| view.get(at(0, 0)))
        .ok_or("no cell")?;
    assert_eq!(cell.value, sheetrs_core::ValueRef::Empty);
    Ok(())
}

#[test]
fn finding_circular_references_gives_the_cell_that_reads_itself() -> TestResult {
    let workbook = workbook_of(&[(0, 0, "A1+1")])?;
    assert_eq!(
        find_circular_references(&workbook),
        vec![vec![(0, at(0, 0))]]
    );
    Ok(())
}

#[test]
fn circular_references_are_found_with_iteration_on() -> TestResult {
    // With iteration on, the calculation gives the loop a number when it settles and `Err:523` when
    // it does not; the loop is a circular reference either way.
    let mut workbook = workbook_of(&[(0, 0, "B1/2+1"), (0, 1, "A1/2")])?;
    let mut settings = sheetrs_core::Settings::default();
    settings.iteration.enabled = true;
    workbook.set_settings(settings);
    assert_eq!(
        find_circular_references(&workbook),
        vec![vec![(0, at(0, 0)), (0, at(0, 1))]]
    );
    Ok(())
}

#[test]
fn circular_references_are_no_circular_calculation_with_iteration_on() -> TestResult {
    let mut workbook = workbook_of(&[(0, 0, "B1/2+1"), (0, 1, "A1/2")])?;
    let mut settings = sheetrs_core::Settings::default();
    settings.iteration.enabled = true;
    workbook.set_settings(settings);
    let report = recalculate(&mut workbook, ALL)?;
    assert_eq!(report.circular_at, []);
    Ok(())
}
