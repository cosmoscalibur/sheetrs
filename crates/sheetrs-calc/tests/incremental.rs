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

#[test]
fn changed_inputs_calculate_their_dependents() -> TestResult {
    let mut workbook = book()?;
    recalculate(&mut workbook, options())?;
    let frozen = Dependencies::of(&workbook).to_bytes();
    let dependencies = Dependencies::from_bytes(&frozen, 2).ok_or("reads back")?;
    assert_eq!(dependencies.to_bytes(), frozen);

    // A2 feeds B2, B3 (a chain), C1 and S2!A1 through B3; the volatile D1 and E1 and the loop are always due.
    let mut changed = workbook.clone();
    changed.set_result(0, at(1, 0), &Value::Number(40.0))?;
    let report = dependencies.recalculate_changed(
        &mut changed,
        &[(0, at(1, 0), at(1, 0))],
        Clock::Fixed(45_000.5),
    )?;
    // B2, B3, C1, S2!A1, plus D1, E1 and the two of the loop.
    assert_eq!(report.calculated, 8);

    // The same change, calculated from nothing, gives the same cells.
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

    // A change nothing reads calculates only what is always due; no change, the same.
    let mut quiet = workbook.clone();
    let none = dependencies.recalculate_changed(&mut quiet, &[], Clock::Fixed(45_000.5))?;
    assert_eq!(none.calculated, 4);
    Ok(())
}

#[test]
fn cut_dependencies_are_refused() -> TestResult {
    let mut workbook = book()?;
    recalculate(&mut workbook, options())?;
    let frozen = Dependencies::of(&workbook).to_bytes();
    // Fewer sheets than the dependencies name, and a place that is not in the sheet, are refused.
    assert!(Dependencies::from_bytes(&frozen, 1).is_none());
    // Bytes after the end are refused.
    let mut crafted = frozen.clone();
    crafted.extend_from_slice(&[0xff; 12]);
    assert!(Dependencies::from_bytes(&crafted, 2).is_none());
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
#[test]
fn dependencies_keep_the_last_cell_and_the_extent_of_an_array() -> TestResult {
    const LAST_ROW: u32 = 1_048_575;
    const LAST_COLUMN: u32 = 16_383;
    let build = |input: f64| -> Result<Workbook, Box<dyn std::error::Error>> {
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
    };
    let mut workbook = build(3.0)?;
    recalculate(&mut workbook, options())?;
    let frozen = Dependencies::of(&workbook).to_bytes();
    let dependencies = Dependencies::from_bytes(&frozen, 1).ok_or("reads back")?;
    assert_eq!(dependencies.to_bytes(), frozen);

    // The three cells of the array are calculated again from the bytes, which `recalculate_changed` would
    // not do (it gives the array its first cell only, as the office does after an edit).
    let mut changed = workbook.clone();
    changed.set_result(0, at(0, 4), &Value::Number(5.0))?;
    dependencies.recalculate_inputs(
        &mut changed,
        &[(0, at(0, 4), at(0, 4))],
        Clock::Fixed(45_000.5),
    )?;
    let mut full = build(5.0)?;
    recalculate(
        &mut full,
        Options {
            all: true,
            ..options()
        },
    )?;
    assert_eq!(values(&changed), values(&full));
    let held = |pos: CellPos| {
        changed
            .sheet("S1")
            .and_then(|view| view.get(pos))
            .map(|cell| cell.to_cell().value)
    };
    assert_eq!(held(at(0, 1)), Some(Value::Number(4.0)));
    assert_eq!(held(at(2, 2)), Some(Value::Number(15.0)));
    Ok(())
}
