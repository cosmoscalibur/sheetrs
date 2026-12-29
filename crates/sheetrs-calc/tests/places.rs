//! The cone of a formula tells the cells it looks at only for their place or their formula.

use sheetrs_calc::Dependencies;
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};
use sheetrs_formula::Resolved;

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

fn formula(text: &str) -> Cell {
    Cell {
        value: Value::Empty,
        formula: Some(Formula::Text(text.to_owned())),
        stale: true,
    }
}

fn one(row: u32, col: u32) -> Resolved {
    Resolved {
        sheets: (0, 0),
        rows: (row, row),
        columns: (col, col),
    }
}

fn book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &formula("ROW(A5)+_xlfn.ISFORMULA(B5)"))?;
    sheet.set(at(1, 0), &formula("SUM(C1)+COLUMN(D1)"))?;
    sheet.set(at(2, 0), &formula("A1+1"))?;
    sheet.finish();
    Ok(workbook)
}

#[test]
fn a_reference_that_gives_its_place_is_a_place_of_the_cone() -> TestResult {
    let workbook = book()?;
    let dependencies = Dependencies::of(&workbook);
    let cone = dependencies.cone(&workbook, 0, at(0, 0), at(0, 0));
    assert_eq!(cone.places, vec![one(4, 0), one(4, 1)]);
    Ok(())
}

#[test]
fn a_reference_that_gives_its_place_is_no_area_of_the_cone() -> TestResult {
    let workbook = book()?;
    let dependencies = Dependencies::of(&workbook);
    let cone = dependencies.cone(&workbook, 0, at(0, 0), at(0, 0));
    assert_eq!(cone.areas.len(), 0);
    Ok(())
}

#[test]
fn a_cone_lists_the_areas_that_a_cell_is_read_by() -> TestResult {
    let workbook = book()?;
    let dependencies = Dependencies::of(&workbook);
    let cone = dependencies.cone(&workbook, 0, at(1, 0), at(1, 0));
    assert_eq!(cone.areas, vec![one(0, 2)]);
    Ok(())
}

#[test]
fn a_cone_lists_the_places_that_a_cell_is_read_by() -> TestResult {
    let workbook = book()?;
    let dependencies = Dependencies::of(&workbook);
    let cone = dependencies.cone(&workbook, 0, at(1, 0), at(1, 0));
    assert_eq!(cone.places, vec![one(0, 3)]);
    Ok(())
}

#[test]
fn the_areas_of_the_cone_are_reached_through_formulas() -> TestResult {
    let workbook = book()?;
    let cone = Dependencies::of(&workbook).cone(&workbook, 0, at(2, 0), at(2, 0));
    assert_eq!(cone.areas, vec![one(0, 0)]);
    Ok(())
}

#[test]
fn the_places_of_the_cone_are_reached_through_formulas() -> TestResult {
    let workbook = book()?;
    let cone = Dependencies::of(&workbook).cone(&workbook, 0, at(2, 0), at(2, 0));
    assert_eq!(cone.places, vec![one(4, 0), one(4, 1)]);
    Ok(())
}

/// Cached values that no formula would give, to tell a formula that was calculated again from one
/// that kept its value.
const CACHED: f64 = 7777.0;

fn cached(text: &str) -> Cell {
    Cell {
        value: Value::Number(CACHED),
        formula: Some(Formula::Text(text.to_owned())),
        stale: false,
    }
}

fn number_at(workbook: &Workbook, pos: CellPos) -> Result<Value, Box<dyn std::error::Error>> {
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    let cell = sheet.get(pos).ok_or("no cell")?;
    Ok(cell.to_cell().value)
}

/// A reference that only gives its place is a reader when the cell it names changes, as every other
/// reader is: the office tells those formulas, and `ISFORMULA` gives another result when the cell
/// goes from a value to a formula. `readers_of` and `Dependencies::recalculate_changed` follow the
/// same rule.
/// The workbook where `A5` changed, with the formulas that read its place and one that does not read it, calculated
/// from the dependencies.
fn after_a_change_of_a5() -> Result<(Workbook, sheetrs_calc::Report), Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(4, 0), &cached("1"))?;
    sheet.set(at(0, 1), &cached("ROW(A5)"))?;
    sheet.set(at(1, 1), &cached("_xlfn.ISFORMULA(A5)"))?;
    sheet.set(at(2, 1), &cached("COLUMNS(A5:C6)"))?;
    sheet.set(at(3, 1), &cached("SUM(D1)"))?;
    sheet.finish();
    let dependencies = Dependencies::of(&workbook);
    let report = dependencies.recalculate_changed(
        &mut workbook,
        &[(0, at(4, 0), at(4, 0))],
        sheetrs_calc::Clock::Fixed(45_000.0),
    )?;
    Ok((workbook, report))
}

#[test]
fn a_changed_cell_calculates_the_three_position_readers() -> TestResult {
    let (_, report) = after_a_change_of_a5()?;
    assert_eq!(report.calculated, 3);
    Ok(())
}

#[test]
fn a_changed_cell_gives_the_position_readers_their_values() -> TestResult {
    let (workbook, _) = after_a_change_of_a5()?;
    for (row, want, reader) in [
        (0, Value::Number(5.0), "ROW"),
        (1, Value::Bool(true), "ISFORMULA"),
        (2, Value::Number(3.0), "COLUMNS"),
    ] {
        assert_eq!(number_at(&workbook, at(row, 1))?, want, "{reader}");
    }
    Ok(())
}

#[test]
fn changed_cell_keeps_the_formulas_that_do_not_read_it() -> TestResult {
    let (workbook, _) = after_a_change_of_a5()?;
    assert_eq!(number_at(&workbook, at(3, 1))?, Value::Number(CACHED));
    Ok(())
}

/// What a cone tells of a whole workbook is told the same whatever formula its walk reaches first.
#[test]
fn a_cone_over_two_cells_is_opaque_and_reaches_as_each_of_them() -> TestResult {
    let by_place = "ROW(A5)";
    let by_text = "SUM(INDIRECT(\"A7\"))";
    for (first, second) in [(by_place, by_text), (by_text, by_place)] {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        sheet.set(at(0, 0), &formula(first))?;
        sheet.set(at(1, 0), &formula(second))?;
        sheet.finish();
        let dependencies = Dependencies::of(&workbook);
        let each = [
            dependencies.cone(&workbook, 0, at(0, 0), at(0, 0)),
            dependencies.cone(&workbook, 0, at(1, 0), at(1, 0)),
        ];
        let both = dependencies.cone_of(
            &workbook,
            &[(0, at(0, 0), at(0, 0)), (0, at(1, 0), at(1, 0))],
        );
        let mut reach = each[0].reach.clone();
        reach.merge(each[1].reach.clone());
        assert!(both.opaque, "{first}, {second}");
        assert_eq!(both.opaque, each[0].opaque || each[1].opaque);
        assert_eq!(both.reach, reach, "{first}, {second}");
    }
    Ok(())
}
