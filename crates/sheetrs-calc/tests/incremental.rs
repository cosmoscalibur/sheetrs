//! A workbook that was calculated is calculated again after a change from its dependencies alone.

use sheetrs_calc::{Clock, Dependencies, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn cell(value: Value, formula: Option<&str>) -> Cell {
    Cell {
        value,
        formula: formula.map(|text| Formula::Text(text.to_owned())),
        stale: formula.is_some(),
    }
}

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

/// Column A holds inputs, B reads them in a chain, C a range, D is volatile and E reads it, F a
/// loop, and the second sheet reads the first.
fn book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut s1 = workbook.sheet_builder("S1");
    for row in 0..5 {
        s1.set(at(row, 0), &cell(Value::Number(f64::from(row + 1)), None))?;
    }
    s1.set(at(0, 1), &cell(Value::Empty, Some("A1*2")))?;
    s1.set(at(1, 1), &cell(Value::Empty, Some("B1+A2")))?;
    s1.set(at(2, 1), &cell(Value::Empty, Some("B2+A3")))?;
    s1.set(at(0, 2), &cell(Value::Empty, Some("SUM(A1:A3)")))?;
    s1.set(at(1, 2), &cell(Value::Empty, Some("SUM(A4:A5)")))?;
    s1.set(at(0, 3), &cell(Value::Empty, Some("RAND()")))?;
    s1.set(at(0, 4), &cell(Value::Empty, Some("D1+A5")))?;
    s1.set(at(0, 5), &cell(Value::Empty, Some("G1+1")))?;
    s1.set(at(0, 6), &cell(Value::Empty, Some("F1+1")))?;
    s1.finish();
    let mut s2 = workbook.sheet_builder("S2");
    s2.set(at(0, 0), &cell(Value::Empty, Some("S1!C1+S1!B3")))?;
    s2.set(at(1, 0), &cell(Value::Empty, Some("S1!C2")))?;
    s2.finish();
    Ok(workbook)
}

fn values(workbook: &Workbook) -> Vec<(usize, CellPos, Value)> {
    workbook
        .sheets()
        .enumerate()
        .flat_map(|(index, view)| {
            view.cells_by_column()
                .map(move |(pos, cell)| (index, pos, cell.to_cell().value))
                .collect::<Vec<_>>()
        })
        .collect()
}

fn options() -> Options {
    Options {
        now: Clock::Fixed(45_000.5),
        all: false,
    }
}

/// The workbook of [`book`] calculated, its dependencies, and the bytes that hold them.
fn calculated_book() -> Result<(Workbook, Dependencies, Vec<u8>), Box<dyn std::error::Error>> {
    let mut workbook = book()?;
    recalculate(&mut workbook, options())?;
    let frozen = Dependencies::of(&workbook).to_bytes();
    let dependencies = Dependencies::from_bytes(&frozen, 2).ok_or("reads back")?;
    Ok((workbook, dependencies, frozen))
}

#[test]
fn dependencies_read_back_from_their_bytes_as_they_were_written() -> TestResult {
    let (_, dependencies, frozen) = calculated_book()?;
    assert_eq!(dependencies.to_bytes(), frozen);
    Ok(())
}

/// `A2` feeds `B2`, `B3` (a chain), `C1` and `S2!A1` through `B3`; the volatile `D1` and `E1` and the loop are always due.
#[test]
fn a_changed_input_calculates_its_dependents_and_what_is_always_due() -> TestResult {
    let (workbook, dependencies, _) = calculated_book()?;
    let mut changed = workbook.clone();
    changed.set_result(0, at(1, 0), &Value::Number(40.0))?;
    let report = dependencies.recalculate_changed(
        &mut changed,
        &[(0, at(1, 0), at(1, 0))],
        Clock::Fixed(45_000.5),
    )?;
    // B2, B3, C1, S2!A1, plus D1, E1 and the two of the loop.
    assert_eq!(report.calculated, 8);
    Ok(())
}

#[test]
fn a_change_calculated_from_the_dependencies_gives_the_cells_of_a_calculation_from_nothing()
-> TestResult {
    let (workbook, dependencies, _) = calculated_book()?;
    let mut changed = workbook.clone();
    changed.set_result(0, at(1, 0), &Value::Number(40.0))?;
    dependencies.recalculate_changed(
        &mut changed,
        &[(0, at(1, 0), at(1, 0))],
        Clock::Fixed(45_000.5),
    )?;
    let mut full = workbook.clone();
    full.set_result(0, at(1, 0), &Value::Number(40.0))?;
    recalculate(
        &mut full,
        Options {
            all: true,
            ..options()
        },
    )?;
    for ((sheet, pos, a), (_, _, b)) in values(&changed).into_iter().zip(values(&full)) {
        // The generator of the random numbers depends on how many times it ran, so the volatile cell is not compared.
        if (sheet, pos) != (0, at(0, 3)) && (sheet, pos) != (0, at(0, 4)) {
            assert_eq!(a, b, "{sheet} {pos:?}");
        }
    }
    Ok(())
}

#[test]
fn no_change_calculates_only_what_is_always_due() -> TestResult {
    let (workbook, dependencies, _) = calculated_book()?;
    let mut quiet = workbook.clone();
    let none = dependencies.recalculate_changed(&mut quiet, &[], Clock::Fixed(45_000.5))?;
    assert_eq!(none.calculated, 4);
    Ok(())
}

#[test]
fn dependencies_that_name_more_sheets_than_the_workbook_has_are_refused() -> TestResult {
    let (_, _, frozen) = calculated_book()?;
    assert!(Dependencies::from_bytes(&frozen, 1).is_none());
    Ok(())
}

#[test]
fn bytes_after_the_end_of_the_dependencies_are_refused() -> TestResult {
    let (_, _, frozen) = calculated_book()?;
    let mut crafted = frozen.clone();
    crafted.extend_from_slice(&[0xff; 12]);
    assert!(Dependencies::from_bytes(&crafted, 2).is_none());
    Ok(())
}

#[test]
fn dependencies_cut_short_are_refused() -> TestResult {
    let (_, _, frozen) = calculated_book()?;
    for length in [0, 1, frozen.len() / 2, frozen.len() - 1] {
        assert!(
            Dependencies::from_bytes(&frozen[..length], 2).is_none(),
            "{length}"
        );
    }
    Ok(())
}

/// The last cell of a sheet, a formula that reads it and a dynamic array of three cells that reads an input
/// to its right: the dependencies of the places at the limits of the sheet and of the extent of an array
/// are kept in the bytes, and a change of the input calculates the same cells as calculating from nothing.
fn array_book(input: f64) -> Result<Workbook, Box<dyn std::error::Error>> {
    const LAST_ROW: u32 = 1_048_575;
    const LAST_COLUMN: u32 = 16_383;
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &cell(Value::Number(1.0), None))?;
    sheet.set(at(0, 4), &cell(Value::Number(input), None))?;
    sheet.set(at(LAST_ROW, LAST_COLUMN), &cell(Value::Empty, Some("A1+1")))?;
    sheet.set(at(0, 1), &cell(Value::Empty, Some("XFD1048576*2")))?;
    sheet.fill_array(at(0, 2), at(0, 2), "_xlfn.SEQUENCE(3)*E1")?;
    sheet.mark_dynamic_array(at(0, 2));
    sheet.finish();
    Ok(workbook)
}

/// The workbook after the change, the bytes of the dependencies and the bytes they write when read back.
type FromTheBytes = (Workbook, Vec<u8>, Vec<u8>);

/// The workbook of `array_book(3.0)` calculated, its dependencies written and read back, and the workbook after
/// the input `E1` is typed over with 5 and calculated again from them.
fn after_the_input_changes_from_the_bytes() -> Result<FromTheBytes, Box<dyn std::error::Error>> {
    let mut workbook = array_book(3.0)?;
    recalculate(&mut workbook, options())?;
    let frozen = Dependencies::of(&workbook).to_bytes();
    let dependencies = Dependencies::from_bytes(&frozen, 1).ok_or("reads back")?;
    let written_again = dependencies.to_bytes();
    // The three cells of the array are calculated again from the bytes, which `recalculate_changed` would
    // not do (it gives the array its first cell only, as the office does after an edit).
    let mut changed = workbook.clone();
    changed.set_result(0, at(0, 4), &Value::Number(5.0))?;
    dependencies.recalculate_inputs(
        &mut changed,
        &[(0, at(0, 4), at(0, 4))],
        Clock::Fixed(45_000.5),
    )?;
    Ok((changed, frozen, written_again))
}

#[test]
fn dependencies_read_back_from_their_bytes_write_the_same_bytes() -> TestResult {
    let (_, frozen, written_again) = after_the_input_changes_from_the_bytes()?;
    assert_eq!(written_again, frozen);
    Ok(())
}

#[test]
fn dependencies_read_back_from_their_bytes_calculate_an_input_as_a_full_run_does() -> TestResult {
    let (changed, _, _) = after_the_input_changes_from_the_bytes()?;
    let mut full = array_book(5.0)?;
    recalculate(
        &mut full,
        Options {
            all: true,
            ..options()
        },
    )?;
    assert_eq!(values(&changed), values(&full));
    Ok(())
}

#[test]
fn dependencies_keep_the_last_cell_of_the_sheet_as_a_reader() -> TestResult {
    let (changed, _, _) = after_the_input_changes_from_the_bytes()?;
    let held = changed
        .sheet("S1")
        .and_then(|view| view.get(at(0, 1)))
        .map(|cell| cell.to_cell().value);
    assert_eq!(held, Some(Value::Number(4.0)));
    Ok(())
}

#[test]
fn dependencies_keep_the_extent_of_an_array() -> TestResult {
    let (changed, _, _) = after_the_input_changes_from_the_bytes()?;
    let held = changed
        .sheet("S1")
        .and_then(|view| view.get(at(2, 2)))
        .map(|cell| cell.to_cell().value);
    assert_eq!(held, Some(Value::Number(15.0)));
    Ok(())
}
