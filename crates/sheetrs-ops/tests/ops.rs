//! The operations on a workbook built in memory.

use sheetrs_core::{
    Cell, CellPos, ErrorKind, Formula, FormulaRef, LineAttrs, LineVisibility, MAX_ROWS,
    SharedMember, Size, Value, ValueRef, Workbook,
};
use sheetrs_ops::{
    Clipboard, Clock, Error, Notes, Operation, Part, PasteShift, PasteSpecial, PasteWhat, Refs,
    RowsRef, SheetRef, execute, parse_address, take_part,
};
use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;

type TestResult = Result<(), Box<dyn std::error::Error>>;

/// Runs of lines, each as its first line and how many follow, as ranges.
fn lines(runs: &[(u32, u32)]) -> Vec<std::ops::Range<u32>> {
    runs.iter()
        .map(|&(first, count)| first..first + count)
        .collect()
}

fn put(
    workbook: &mut Workbook,
    cells: &[(u32, u32, Value, Option<&str>, bool)],
) -> Result<(), Box<dyn std::error::Error>> {
    let mut builder = workbook.sheet_builder("S1");
    for (row, col, value, formula, stale) in cells {
        builder.set(
            CellPos {
                row: *row,
                col: *col,
            },
            &Cell {
                value: value.clone(),
                formula: formula.map(|text| Formula::Text(text.to_owned())),
                stale: *stale,
            },
        )?;
    }
    builder.finish();
    Ok(())
}

/// The attributes of a row or column: hidden or not, with a height in points when it has one.
fn line(hidden: bool, height: Option<f64>) -> LineAttrs {
    LineAttrs {
        visibility: if hidden {
            LineVisibility::Hidden
        } else {
            LineVisibility::Shown
        },
        size: height.map(Size::Points),
        custom: height.is_some(),
        style: None,
        extra: String::new(),
    }
}

fn cell(workbook: &Workbook, row: u32, col: u32) -> Option<Cell> {
    workbook
        .sheet("S1")
        .and_then(|view| view.get(CellPos { row, col }))
        .map(|view| view.to_cell())
}

#[test]
fn error_formula_becomes_empty_text() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Error(ErrorKind::DivZero), Some("1/0"), false)],
    )?;
    apply(
        &mut workbook,
        &ops::to_values("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 }),
    )?;
    let converted = cell(&workbook, 0, 0).ok_or("no cell")?;
    assert_eq!(converted.value, Value::Text("".into()));
    assert_eq!(converted.formula, None);
    Ok(())
}

#[test]
fn an_uncalculated_formula_is_not_a_value() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Number(1.0), Some("1+0"), true)],
    )?;
    let result = apply(
        &mut workbook,
        &ops::to_values("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 }),
    );
    assert!(matches!(result, Err(Error::NotCalculated)));
    assert!(cell(&workbook, 0, 0).ok_or("no cell")?.formula.is_some());
    Ok(())
}

#[test]
fn a_missing_sheet_is_reported() {
    let mut workbook = Workbook::new();
    let result = apply(&mut workbook, &ops::delete_rows("Missing", 0..1));
    assert!(matches!(result, Err(Error::NoSuchSheet(name)) if name == "Missing"));
}

/// A workbook whose sheet `S1` has the array formula `ROW(1:3)` over `first` to `last`.
fn make_workbook_with_lone_array(
    first: (u32, u32),
    last: (u32, u32),
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.fill_array(
        CellPos {
            row: first.0,
            col: first.1,
        },
        CellPos {
            row: last.0,
            col: last.1,
        },
        "ROW(1:3)",
    )?;
    builder.finish();
    Ok(workbook)
}

type ArrayProbe = (&'static str, (u32, u32), (u32, u32), Operation);

/// The probes of `array_edit_observations.tsv` over the array formulas that they set up: the array, the operation that
/// the probe applies, and the name of the probe. Whether the office refused it is what the table says.
fn array_probes() -> Vec<ArrayProbe> {
    // The arrays are `A1:A3` (the default), `D1:E2`, `A5:A7`, `B1:B3` and `A2:A4`.
    let a = ((0, 0), (2, 0));
    let wide = ((0, 3), (1, 4));
    let lower = ((4, 0), (6, 0));
    let right = ((0, 1), (2, 1));
    let from_a2 = ((1, 0), (3, 0));
    vec![
        ("delete_first_row", a, ops::delete_rows("S1", 0..1)),
        ("delete_middle_row", a, ops::delete_rows("S1", 1..2)),
        ("delete_last_row", a, ops::delete_rows("S1", 2..3)),
        ("delete_two_rows_of_three", a, ops::delete_rows("S1", 0..2)),
        ("delete_all_rows", a, ops::delete_rows("S1", 0..3)),
        ("insert_inside", a, ops::insert_rows("S1", 1..2)),
        ("insert_before", a, ops::insert_rows("S1", 0..1)),
        ("insert_after", a, ops::insert_rows("S1", 3..4)),
        ("delete_first_column", wide, ops::delete_columns("S1", 3..4)),
        ("delete_both_columns", wide, ops::delete_columns("S1", 3..5)),
        (
            "insert_column_inside",
            wide,
            ops::insert_columns("S1", 4..5),
        ),
        (
            "lower_array_insert_above",
            lower,
            ops::insert_rows("S1", 1..2),
        ),
        (
            "lower_array_delete_above",
            lower,
            ops::delete_rows("S1", 1..3),
        ),
        (
            "right_array_insert_column_left",
            right,
            ops::insert_columns("S1", 0..1),
        ),
        (
            "right_array_delete_column_left",
            right,
            ops::delete_columns("S1", 0..1),
        ),
        (
            "right_array_insert_row_inside_rows",
            right,
            ops::insert_rows("S1", 1..2),
        ),
        (
            "right_array_insert_column_right",
            right,
            ops::insert_columns("S1", 2..3),
        ),
        (
            "right_array_delete_whole_column",
            right,
            ops::delete_columns("S1", 1..2),
        ),
        (
            "array_a2_insert_at_first_row",
            from_a2,
            ops::insert_rows("S1", 1..2),
        ),
        (
            "array_a2_insert_above_first_row",
            from_a2,
            ops::insert_rows("S1", 0..1),
        ),
        (
            "wide_insert_at_first_column",
            wide,
            ops::insert_columns("S1", 3..4),
        ),
        (
            "wide_insert_before_first_column",
            wide,
            ops::insert_columns("S1", 2..3),
        ),
    ]
    .into_iter()
    .map(|(name, (first, last), operation)| (name, first, last, operation))
    .collect()
}

/// The probes of the table that the office refused (`refused`) or did not, each applied over its
/// array, and the name of those whose result is not the expected one.
fn array_probes_of_the_office(refused: bool) -> Result<(), Box<dyn std::error::Error>> {
    let table = include_str!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../sheetrs-testkit/data/array_edit_observations.tsv"
    ));
    let probes = array_probes();
    let mut seen = 0;
    let mut found = Vec::new();
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let Some((name, first, last, operation)) = probes
            .iter()
            .find(|(name, ..)| Some(name) == fields.first())
        else {
            continue;
        };
        if (fields[1] != "ok") != refused {
            continue;
        }
        let mut workbook = make_workbook_with_lone_array(*first, *last)?;
        let result = apply(&mut workbook, operation);
        let as_expected = if refused {
            matches!(result, Err(Error::ArrayFormula))
        } else {
            result.is_ok()
        };
        if !as_expected {
            found.push(format!("{name}: {result:?}"));
        }
        seen += 1;
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    assert!(
        seen > 0,
        "the table has probes that the office refused: {refused}"
    );
    Ok(())
}

/// An operation that reaches part of an array formula, or inserts a line where the array starts, is refused as the office
/// refuses it.
#[test]
fn array_formula_edits_are_refused_as_the_office_refuses_them() -> TestResult {
    array_probes_of_the_office(true)
}

/// An operation that moves an array formula whole, removes it whole or leaves it alone is not refused.
#[test]
fn array_formula_edits_that_the_office_accepts_are_accepted() -> TestResult {
    array_probes_of_the_office(false)
}

#[test]
fn every_array_probe_is_in_the_table_of_the_office() {
    let table = include_str!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../sheetrs-testkit/data/array_edit_observations.tsv"
    ));
    for (name, ..) in array_probes() {
        assert!(
            table
                .lines()
                .any(|line| line.split('\t').next() == Some(name)),
            "{name} is not in the table"
        );
    }
}

/// A workbook whose sheet `S1` holds `SHEET()` in `A1` and `SHEETS()` in `A2`, copied to `Copy` right after it, and
/// calculated.
fn workbook_reading_sheet_and_sheets() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(-1.0), Some("_xlfn.SHEET()"), true),
            (1, 0, Value::Number(-1.0), Some("_xlfn.SHEETS()"), true),
        ],
    )?;
    apply(&mut workbook, &duplicate("S1", Some("Copy"), 1))?;
    recalculated(&mut workbook, true)?;
    Ok(workbook)
}

fn value_in_first_column(workbook: &Workbook, sheet: &str, row: u32) -> Option<Value> {
    workbook.sheet(sheet).and_then(|view| {
        view.get(CellPos { row, col: 0 })
            .map(|cell| cell.to_cell().value)
    })
}

#[test]
fn sheet_of_a_copy_gives_the_place_of_each_sheet() -> TestResult {
    let workbook = workbook_reading_sheet_and_sheets()?;
    assert_eq!(
        value_in_first_column(&workbook, "S1", 0),
        Some(Value::Number(1.0))
    );
    assert_eq!(
        value_in_first_column(&workbook, "Copy", 0),
        Some(Value::Number(2.0))
    );
    Ok(())
}

#[test]
fn sheets_of_a_copy_gives_the_count_in_each_sheet() -> TestResult {
    let workbook = workbook_reading_sheet_and_sheets()?;
    assert_eq!(
        value_in_first_column(&workbook, "S1", 1),
        Some(Value::Number(2.0))
    );
    assert_eq!(
        value_in_first_column(&workbook, "Copy", 1),
        Some(Value::Number(2.0))
    );
    Ok(())
}

#[test]
fn sheet_follows_a_sheet_that_moves_and_one_that_is_added() -> TestResult {
    let mut workbook = workbook_reading_sheet_and_sheets()?;
    apply(
        &mut workbook,
        &Operation::MoveSheet {
            sheet: "Copy".to_owned(),
            position: 0,
        },
    )?;
    apply(
        &mut workbook,
        &Operation::AddSheet {
            name: "Third".to_owned(),
            position: 2,
        },
    )?;
    recalculated(&mut workbook, true)?;
    assert_eq!(
        value_in_first_column(&workbook, "Copy", 0),
        Some(Value::Number(1.0))
    );
    assert_eq!(
        value_in_first_column(&workbook, "S1", 0),
        Some(Value::Number(2.0))
    );
    Ok(())
}

#[test]
fn sheets_follows_a_sheet_that_is_added() -> TestResult {
    let mut workbook = workbook_reading_sheet_and_sheets()?;
    apply(
        &mut workbook,
        &Operation::AddSheet {
            name: "Third".to_owned(),
            position: 2,
        },
    )?;
    recalculated(&mut workbook, true)?;
    assert_eq!(
        value_in_first_column(&workbook, "S1", 1),
        Some(Value::Number(3.0))
    );
    Ok(())
}

#[test]
fn an_array_whose_rows_are_all_deleted_goes() -> TestResult {
    let mut workbook = make_workbook_with_lone_array((0, 0), (2, 0))?;
    apply(&mut workbook, &ops::delete_rows("S1", 0..3))?;
    assert_eq!(array_rows(&workbook)?, Vec::<(u32, u32)>::new());
    assert_eq!(workbook.sheet("S1").ok_or("no sheet")?.len(), 0);
    Ok(())
}

#[test]
fn an_array_whose_columns_are_all_deleted_goes() -> TestResult {
    let mut workbook = make_workbook_with_lone_array((0, 3), (1, 4))?;
    apply(&mut workbook, &ops::delete_columns("S1", 3..5))?;
    assert_eq!(array_rows(&workbook)?, Vec::<(u32, u32)>::new());
    Ok(())
}

#[test]
fn an_array_below_deleted_rows_moves_up() -> TestResult {
    let mut workbook = make_workbook_with_lone_array((4, 0), (6, 0))?;
    apply(&mut workbook, &ops::delete_rows("S1", 1..3))?;
    assert_eq!(array_rows(&workbook)?, vec![(2, 4)]);
    Ok(())
}

#[test]
fn converting_part_of_an_array_changes_nothing() -> TestResult {
    let mut workbook = make_workbook_with_lone_array((0, 0), (2, 0))?;
    let cell = |row| CellPos { row, col: 0 };
    let before = workbook.fingerprint();
    apply(&mut workbook, &ops::to_values("S1", cell(1), cell(1)))?;
    assert_eq!(workbook.fingerprint(), before);
    Ok(())
}

#[test]
fn a_copy_repeats_over_a_range_larger_than_it() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(2.0), Some("A1+1"), false),
        ],
    )?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 0), (0, 1))),
            paste(rect("S1", (4, 0), (4, 4))),
        ],
    )?;
    // The two cells repeat over five columns: the third repeat has only its first cell.
    assert_eq!(held(&workbook, "S1", 4, 0).0, Value::Number(1.0));
    assert_eq!(clip_formula(&workbook, "S1", 4, 1).as_deref(), Some("A5+1"));
    assert_eq!(clip_formula(&workbook, "S1", 4, 3).as_deref(), Some("C5+1"));
    Ok(())
}

#[test]
fn a_last_repeat_of_a_copy_that_does_not_fit_is_cut() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(2.0), Some("A1+1"), false),
        ],
    )?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 0), (0, 1))),
            paste(rect("S1", (4, 0), (4, 4))),
        ],
    )?;
    assert_eq!(held(&workbook, "S1", 4, 4).0, Value::Number(1.0));
    assert_eq!(clip_formula(&workbook, "S1", 4, 5), None);
    Ok(())
}

#[test]
fn a_paste_repeats_up_to_the_rows_of_a_column() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(7.0), None, false)])?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 0), (0, 0))),
            paste(rect("S1", (0, 1), (19_999, 1))),
        ],
    )?;
    assert_eq!(held(&workbook, "S1", 19_999, 1).0, Value::Number(7.0));
    Ok(())
}

#[test]
fn a_cut_goes_in_the_first_place_of_a_larger_range() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(7.0), None, false)])?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (0, 0))),
            paste(rect("S1", (3, 0), (3, 2))),
        ],
    )?;
    assert_eq!(held(&workbook, "S1", 0, 0).0, Value::Empty);
    Ok(())
}

#[test]
fn a_cut_is_a_copy_in_the_other_places_of_a_larger_range() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(7.0), None, false)])?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (0, 0))),
            paste(rect("S1", (3, 0), (3, 2))),
        ],
    )?;
    for col in 0..3 {
        assert_eq!(held(&workbook, "S1", 3, col).0, Value::Number(7.0), "{col}");
    }
    Ok(())
}

#[test]
fn the_last_repeat_of_a_paste_near_the_edge_of_the_sheet_is_cut_and_fits() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1, 0, Value::Number(2.0), None, false),
            (2, 0, Value::Number(3.0), None, false),
        ],
    )?;
    let clipboard = Clipboard::new();
    // The block has three rows and the range five, up to the last row of the sheet: the second
    // repeat has two rows to go on, which fit.
    let last = sheetrs_core::MAX_ROWS - 1;
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 0), (2, 0))),
            paste(rect("S1", (last - 4, 2), (last, 2))),
        ],
    )?;
    assert_eq!(held(&workbook, "S1", last - 1, 2).0, Value::Number(1.0));
    assert_eq!(held(&workbook, "S1", last, 2).0, Value::Number(2.0));
    Ok(())
}

#[test]
fn a_paste_that_would_repeat_the_cells_too_many_times_is_refused_and_changes_nothing() -> TestResult
{
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let clipboard = Clipboard::new();
    let result = run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 0), (0, 0))),
            // 33 whole columns are more cells than the store takes.
            paste(rect("S1", (0, 2), (MAX_ROWS - 1, 34))),
        ],
    );
    assert!(matches!(result, Err(Error::UnsupportedPaste)));
    assert_eq!(held(&workbook, "S1", 0, 2).0, Value::Empty);
    Ok(())
}

/// The workbook, the clipboard and the result of a paste over an array.
type PasteOverArray = (Workbook, Clipboard, Result<(), Error>);

/// A cut of two cells waits in the clipboard, and it is pasted with an array formula in the way of the second
/// repeat.
fn cut_repeated_over_an_array() -> Result<PasteOverArray, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    for (row, value) in [(0, 1.0), (1, 2.0)] {
        builder.set(
            CellPos { row, col: 0 },
            &Cell {
                value: Value::Number(value),
                formula: None,
                stale: false,
            },
        )?;
    }
    builder.fill_array(
        CellPos { row: 6, col: 4 },
        CellPos { row: 7, col: 5 },
        "ROW(1:2)",
    )?;
    builder.finish();
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 0)))],
    )?;
    let result = run(
        &mut workbook,
        &clipboard,
        &[paste(rect("S1", (5, 4), (8, 5)))],
    );
    Ok((workbook, clipboard, result))
}

#[test]
fn a_repeated_paste_over_part_of_an_array_formula_writes_nothing() -> TestResult {
    let (workbook, _, result) = cut_repeated_over_an_array()?;
    result?;
    assert_eq!(held(&workbook, "S1", 5, 4).0, Value::Empty);
    Ok(())
}

#[test]
fn a_cut_stays_a_cut_when_a_repeat_of_its_paste_writes_nothing() -> TestResult {
    let (mut workbook, clipboard, _) = cut_repeated_over_an_array()?;
    run(
        &mut workbook,
        &clipboard,
        &[paste(rect("S1", (0, 2), (0, 2)))],
    )?;
    assert_eq!(held(&workbook, "S1", 0, 2).0, Value::Number(1.0));
    assert_eq!(held(&workbook, "S1", 1, 2).0, Value::Number(2.0));
    Ok(())
}

#[test]
fn a_copy_repeats_into_another_sheet() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(2.0), None, false),
        ],
    )?;
    workbook.add_sheet("S2", 1);
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 0), (0, 1))),
            paste(rect("S2", (0, 0), (0, 4))),
        ],
    )?;
    for (col, value) in [(0, 1.0), (1, 2.0), (2, 1.0), (3, 2.0), (4, 1.0)] {
        assert_eq!(held(&workbook, "S2", 0, col).0, Value::Number(value));
    }
    Ok(())
}

#[test]
fn a_formula_that_reads_cut_cells_follows_them_to_the_first_place_of_a_repeat() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(2.0), None, false),
            (3, 0, Value::Number(2.0), Some("A1+1"), false),
        ],
    )?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (0, 1))),
            paste(rect("S1", (5, 0), (5, 4))),
        ],
    )?;
    assert_eq!(clip_formula(&workbook, "S1", 3, 0).as_deref(), Some("A6+1"));
    Ok(())
}

#[test]
fn a_repeat_of_a_cut_is_a_constant_copy() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(2.0), None, false),
            (3, 0, Value::Number(2.0), Some("A1+1"), false),
        ],
    )?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (0, 1))),
            paste(rect("S1", (5, 0), (5, 4))),
        ],
    )?;
    assert_eq!(held(&workbook, "S1", 5, 2).0, Value::Number(1.0));
    assert_eq!(clip_formula(&workbook, "S1", 5, 2), None);
    Ok(())
}

#[test]
fn a_paste_of_part_of_an_array_over_a_larger_range_is_refused_and_changes_nothing() -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.fill_array(
        CellPos { row: 0, col: 0 },
        CellPos { row: 1, col: 0 },
        "ROW(1:2)",
    )?;
    builder.finish();
    let clipboard = Clipboard::new();
    let result = run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 0), (0, 0))),
            paste(rect("S1", (4, 2), (6, 3))),
        ],
    );
    assert!(matches!(result, Err(Error::UnsupportedPaste)));
    assert_eq!(held(&workbook, "S1", 4, 2).0, Value::Empty);
    Ok(())
}

/// Two whole rows (`A1:XFD2`-like) on the clipboard.
fn clipboard_with_two_whole_rows() -> Result<(Workbook, Clipboard), Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1, 0, Value::Number(2.0), None, false),
        ],
    )?;
    let clipboard = Clipboard::new();
    let rows = rect("S1", (0, 0), (1, sheetrs_core::MAX_COLS - 1));
    run(&mut workbook, &clipboard, &[copy(rows)])?;
    Ok((workbook, clipboard))
}

#[test]
fn whole_rows_repeat_over_rows_and_the_last_repeat_is_cut_after_its_first_row() -> TestResult {
    let (mut workbook, clipboard) = clipboard_with_two_whole_rows()?;
    run(
        &mut workbook,
        &clipboard,
        &[paste(rect("S1", (4, 0), (8, 0)))],
    )?;
    for (row, value) in [(4, 1.0), (5, 2.0), (6, 1.0), (7, 2.0), (8, 1.0)] {
        assert_eq!(held(&workbook, "S1", row, 0).0, Value::Number(value));
    }
    assert_eq!(held(&workbook, "S1", 9, 0).0, Value::Empty);
    Ok(())
}

#[test]
fn whole_rows_are_refused_over_several_columns() -> TestResult {
    let (mut workbook, clipboard) = clipboard_with_two_whole_rows()?;
    let result = run(
        &mut workbook,
        &clipboard,
        &[paste(rect("S1", (11, 0), (12, 2)))],
    );
    assert!(matches!(result, Err(Error::PasteOutOfRange)));
    assert_eq!(held(&workbook, "S1", 11, 0).0, Value::Empty);
    Ok(())
}

#[test]
fn a_cut_is_still_followed_after_lines_are_inserted_or_deleted() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 3, Value::Number(10.0), Some("A1*10"), false),
        ],
    )?;
    let clipboard = Clipboard::new();
    // The cut keeps the coordinates of its cells: the reader, now in the second row, reads the
    // second row of the first column, which is not what was cut, so it stays; deleting the row
    // that was added puts it back on the cut cell, and it follows.
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (0, 0))),
            ops::insert_rows("S1", 0..1),
            ops::delete_rows("S1", 0..1),
            paste(rect("S1", (8, 0), (8, 0))),
        ],
    )?;
    assert_eq!(held(&workbook, "S1", 8, 0).0, Value::Number(1.0));
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 3).as_deref(),
        Some("A9*10")
    );
    Ok(())
}

#[test]
fn a_name_deleted_after_a_copy_is_read_as_an_error_by_the_paste() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(1.0), Some("SUM(gone)+scoped"), false),
        ],
    )?;
    for (name, scope) in [("gone", None), ("scoped", Some(0))] {
        workbook.define_name_replacing(sheetrs_core::NamedExpression {
            name: name.to_owned(),
            scope,
            expression: "S1!$A$1".to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 1), (0, 1))),
            Operation::delete_name(sheetrs_ops::NameRef {
                name: "gone".to_owned(),
                sheet: None,
            }),
            paste(rect("S1", (4, 1), (4, 1))),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 4, 1).as_deref(),
        Some("SUM(#NAME?)+scoped")
    );
    Ok(())
}

#[test]
fn a_name_deleted_after_a_copy_stays_in_the_formula_that_was_copied() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 1, Value::Number(1.0), Some("SUM(gone)"), false)],
    )?;
    workbook.define_name_replacing(sheetrs_core::NamedExpression {
        name: "gone".to_owned(),
        scope: None,
        expression: "S1!$A$1".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 1), (0, 1))),
            Operation::delete_name(sheetrs_ops::NameRef {
                name: "gone".to_owned(),
                sheet: None,
            }),
            paste(rect("S1", (4, 1), (4, 1))),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 1).as_deref(),
        Some("SUM(gone)")
    );
    Ok(())
}

#[test]
fn a_reader_of_a_cell_that_no_longer_matches_stays_a_formula() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Text("foo".into()), None, false),
            (1, 0, Value::Text("foo".into()), None, false),
            (0, 1, Value::Text("foo".into()), Some("A1"), false),
            (
                1,
                1,
                Value::Text("foofoo".into()),
                Some("A2&\"foo\""),
                false,
            ),
        ],
    )?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[Operation::FindReplace {
            within: rect("S1", (0, 0), (2, 3)).into(),
            search: sheetrs_ops::Search {
                text: "foo".to_owned(),
                matching: sheetrs_ops::Matching::Contains,
                case_sensitive: false,
                by_row: false,
                syntax: sheetrs_ops::Syntax::Text,
                look_in: sheetrs_ops::SearchIn::Values,
                filtered_rows: false,
            },
            replacement: "zap".to_owned(),
        }],
    )?;
    // B1 reads A1, which no longer matches when the search gets to it, so it stays a formula;
    // B2 reads A2 and shows `zapfoo`, which matches, so it becomes a constant.
    assert_eq!(held(&workbook, "S1", 0, 1).0, Value::Text("zap".into()));
    assert_eq!(clip_formula(&workbook, "S1", 0, 1).as_deref(), Some("A1"));
    Ok(())
}

#[test]
fn a_reader_of_a_cell_that_matches_becomes_a_constant() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Text("foo".into()), None, false),
            (1, 0, Value::Text("foo".into()), None, false),
            (0, 1, Value::Text("foo".into()), Some("A1"), false),
            (
                1,
                1,
                Value::Text("foofoo".into()),
                Some("A2&\"foo\""),
                false,
            ),
        ],
    )?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[Operation::FindReplace {
            within: rect("S1", (0, 0), (2, 3)).into(),
            search: sheetrs_ops::Search {
                text: "foo".to_owned(),
                matching: sheetrs_ops::Matching::Contains,
                case_sensitive: false,
                by_row: false,
                syntax: sheetrs_ops::Syntax::Text,
                look_in: sheetrs_ops::SearchIn::Values,
                filtered_rows: false,
            },
            replacement: "zap".to_owned(),
        }],
    )?;
    assert_eq!(held(&workbook, "S1", 1, 1).0, Value::Text("zapzap".into()));
    assert_eq!(clip_formula(&workbook, "S1", 1, 1), None);
    Ok(())
}

#[test]
fn a_replacement_visits_by_columns_whatever_the_search_says() -> TestResult {
    // `A2` reads `B1`: it is visited before `B1` is replaced, and it still shows what matches, also when the search
    // is by rows (which the oracle does not honor when it replaces).
    for by_row in [false, true] {
        let mut workbook = Workbook::new();
        put(
            &mut workbook,
            &[
                (0, 1, Value::Text("foo".into()), None, false),
                (1, 0, Value::Text("foo".into()), Some("B1"), false),
            ],
        )?;
        run(
            &mut workbook,
            &Clipboard::new(),
            &[Operation::FindReplace {
                within: rect("S1", (0, 0), (1, 1)).into(),
                search: sheetrs_ops::Search {
                    text: "foo".to_owned(),
                    matching: sheetrs_ops::Matching::Contains,
                    case_sensitive: false,
                    by_row,
                    syntax: sheetrs_ops::Syntax::Text,
                    look_in: sheetrs_ops::SearchIn::Values,
                    filtered_rows: false,
                },
                replacement: "zap".to_owned(),
            }],
        )?;
        assert_eq!(held(&workbook, "S1", 0, 1).0, Value::Text("zap".into()));
        assert_eq!(held(&workbook, "S1", 1, 0).0, Value::Text("zap".into()));
        assert_eq!(clip_formula(&workbook, "S1", 1, 0), None, "by_row {by_row}");
    }
    Ok(())
}

/// An XLSX of one sheet, `S1`, with a note in each of `A1`, `B2`, `C3` and `D4`: the part with their
/// texts, the legacy drawing that places them and the relationships of the sheet.
fn workbook_with_notes() -> Result<Workbook, Box<dyn std::error::Error>> {
    use std::fmt::Write as _;
    use std::io::{Cursor, Read, Write};
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    bytes.set_position(0);
    let mut source = zip::ZipArchive::new(bytes)?;
    let mut target = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    for index in 0..source.len() {
        let mut file = source.by_index(index)?;
        let name = file.name()?.into_owned();
        let mut content = Vec::new();
        file.read_to_end(&mut content)?;
        target.start_file(name, options)?;
        target.write_all(&content)?;
    }
    let notes = [("A1", 0, 0), ("B2", 1, 1), ("C3", 2, 2), ("D4", 3, 3)];
    let mut comments = String::new();
    let mut shapes = String::new();
    for (cell, row, column) in notes {
        write!(
            comments,
            "<comment ref=\"{cell}\" authorId=\"0\"><text><t>note {cell}</t></text></comment>"
        )?;
        write!(
            shapes,
            "<v:shape id=\"{cell}\"><x:ClientData ObjectType=\"Note\"><x:Anchor>{}, 15, {row}, 2, {}, 15, {}, 4</x:Anchor><x:Row>{row}</x:Row><x:Column>{column}</x:Column></x:ClientData></v:shape>",
            column + 1,
            column + 3,
            row + 4
        )?;
    }
    for (name, text) in [
        (
            "xl/comments1.xml",
            format!("<comments><authors><author>a</author></authors><commentList>{comments}</commentList></comments>"),
        ),
        (
            "xl/drawings/vmlDrawing1.vml",
            format!("<xml xmlns:v=\"v\" xmlns:x=\"x\">{shapes}</xml>"),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            "<Relationships><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments1.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/vmlDrawing1.vml\"/></Relationships>".to_owned(),
        ),
    ] {
        target.start_file(name, options)?;
        target.write_all(text.as_bytes())?;
    }
    let packed = target.finish()?;
    Ok(sheetrs_xlsx::read(Cursor::new(packed.into_inner()))?)
}

/// The cells with a note in the part of the texts of the workbook of [`workbook_with_notes`], and
/// those that the legacy drawing places a note in, each as its reference.
fn noted_cells(workbook: &Workbook) -> (Vec<String>, Vec<String>) {
    let text_of = |name: &str| {
        workbook
            .opaque()
            .and_then(|package| package.parts.iter().find(|part| part.name == name))
            .map_or_default(|part| String::from_utf8_lossy(&part.bytes).into_owned())
    };
    let comments: Vec<String> = text_of("xl/comments1.xml")
        .split("ref=\"")
        .skip(1)
        .filter_map(|part| part.split('"').next().map(str::to_owned))
        .collect();
    let drawing = text_of("xl/drawings/vmlDrawing1.vml");
    let letter = |column: u32| char::from(b'A' + u8::try_from(column).unwrap_or(0));
    let placed: Vec<String> = drawing
        .split("<x:Row>")
        .skip(1)
        .filter_map(|part| {
            let row: u32 = part.split('<').next()?.parse().ok()?;
            let column: u32 = part
                .split("<x:Column>")
                .nth(1)?
                .split('<')
                .next()?
                .parse()
                .ok()?;
            Some(format!("{}{}", letter(column), row + 1))
        })
        .collect();
    (comments, placed)
}

/// What the office was observed to leave of four notes when rows or columns are inserted or deleted
/// (`note_observations.tsv`): they move with their cells and the one of a deleted line goes. The
/// notes that `drawing` says are those whose drawing is placed, and otherwise those whose text is kept.
fn notes_after_the_edits(drawing: bool) -> TestResult {
    let table = std::fs::read_to_string(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../sheetrs-testkit/data/note_observations.tsv"
    ))?;
    let operations: Vec<(&str, Operation)> = vec![
        ("delete_row_before", ops::delete_rows("S1", 0..1)),
        ("delete_row_of_a_note", ops::delete_rows("S1", 1..2)),
        ("delete_rows_two_notes", ops::delete_rows("S1", 1..3)),
        ("delete_row_without_notes", ops::delete_rows("S1", 4..5)),
        ("delete_column_before", ops::delete_columns("S1", 0..1)),
        ("delete_column_of_a_note", ops::delete_columns("S1", 1..2)),
        ("delete_columns_two_notes", ops::delete_columns("S1", 1..3)),
        ("insert_row_before_all", ops::insert_rows("S1", 0..1)),
        ("insert_row_between", ops::insert_rows("S1", 2..3)),
        ("insert_rows_two", ops::insert_rows("S1", 1..3)),
        ("insert_column_before_all", ops::insert_columns("S1", 0..1)),
        ("insert_column_between", ops::insert_columns("S1", 2..3)),
    ];
    let mut found = Vec::new();
    for line in table.lines().filter(|line| !line.is_empty()) {
        let mut fields = line.split('\t');
        let (Some(name), Some(_), expected) = (fields.next(), fields.next(), fields.next()) else {
            continue;
        };
        let expected: Vec<String> = expected
            .unwrap_or("")
            .split(';')
            .filter(|cell| !cell.is_empty())
            .map(str::to_owned)
            .collect();
        let Some((_, operation)) = operations.iter().find(|(probe, _)| *probe == name) else {
            continue;
        };
        let mut workbook = workbook_with_notes()?;
        apply(&mut workbook, operation)?;
        let (comments, placed) = noted_cells(&workbook);
        let sorted = |mut cells: Vec<String>| {
            cells.sort_by_key(|cell| {
                let row: u32 = cell[1..].parse().unwrap_or(0);
                (row, cell.as_bytes()[0])
            });
            cells
        };
        let (comments, placed) = (sorted(comments), sorted(placed));
        let (kind, got) = if drawing {
            ("drawing", placed)
        } else {
            ("texts", comments)
        };
        if got != expected {
            found.push(format!("{name}: office {expected:?}, {kind} {got:?}"));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn the_texts_of_notes_follow_the_lines_that_are_inserted_or_deleted_as_the_office_has_them()
-> TestResult {
    notes_after_the_edits(false)
}

#[test]
fn the_drawings_of_notes_follow_the_lines_that_are_inserted_or_deleted_as_the_office_has_them()
-> TestResult {
    notes_after_the_edits(true)
}

#[test]
fn deleting_several_sheets_at_once_gives_what_deleting_them_one_by_one_gives() -> TestResult {
    let build = || {
        book(&[
            (
                "S1",
                &[(0, 0, Value::Number(0.0), Some("S2!A1+S3!A1+S4!A1"), false)],
            ),
            ("S2", &[(0, 0, Value::Number(2.0), None, false)]),
            ("S3", &[(0, 0, Value::Number(3.0), Some("S2!A1*2"), false)]),
            ("S4", &[(0, 0, Value::Number(4.0), None, false)]),
        ])
    };
    for names in [["S2", "S3"], ["S3", "S2"], ["S3", "S4"], ["S2", "S4"]] {
        let mut together = build()?;
        let refs = sheetrs_ops::Refs::of(
            names
                .iter()
                .map(|name| {
                    sheetrs_ops::SheetRef {
                        sheet: (*name).to_owned(),
                    }
                    .into()
                })
                .collect(),
        );
        apply(&mut together, &Operation::Delete { target: refs })?;
        let mut apart = build()?;
        for name in names {
            apply(&mut apart, &Operation::delete_sheet(name))?;
        }
        assert_eq!(together.fingerprint(), apart.fingerprint(), "{names:?}");
        assert_eq!(sheet_names(&together), sheet_names(&apart), "{names:?}");
    }
    Ok(())
}

#[test]
fn deleting_columns_moves_the_cells_after_them() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(2.0), None, false),
            (0, 2, Value::Number(3.0), None, false),
            (1, 2, Value::Number(5.0), Some("A1+C1"), false),
        ],
    )?;
    apply(&mut workbook, &ops::delete_columns("S1", 1..2))?;
    assert_eq!(
        cell(&workbook, 0, 1).ok_or("no cell")?.value,
        Value::Number(3.0)
    );
    Ok(())
}

#[test]
fn deleting_columns_rewrites_the_formulas_of_the_cells_that_move() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(2.0), None, false),
            (0, 2, Value::Number(3.0), None, false),
            (1, 2, Value::Number(5.0), Some("A1+C1"), false),
        ],
    )?;
    apply(&mut workbook, &ops::delete_columns("S1", 1..2))?;
    let moved = cell(&workbook, 1, 1).ok_or("no cell")?;
    assert_eq!(moved.formula, Some(Formula::Text("A1+B1".to_owned())));
    assert!(cell(&workbook, 1, 2).is_none());
    Ok(())
}

#[test]
fn a_deletion_moves_a_name_that_leaves_a_parenthesis_open() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(2, 0, Value::Number(3.0), None, false)])?;
    workbook.define_name_replacing(sheetrs_core::NamedExpression {
        name: "open".to_owned(),
        scope: None,
        expression: "SUM(S1!$A$2:$A$3".to_owned(),
        base: CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    apply(&mut workbook, &ops::delete_rows("S1", 0..1))?;
    let name = workbook.names().first().ok_or("no name")?;
    assert!(
        name.expression.ends_with("!$A$1:$A$2)"),
        "{}",
        name.expression
    );
    Ok(())
}

#[test]
fn a_deletion_keeps_the_text_of_a_name_that_was_already_lost() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(2, 0, Value::Number(3.0), None, false)])?;
    workbook.define_name_replacing(sheetrs_core::NamedExpression {
        name: "lost".to_owned(),
        scope: None,
        expression: "S1!#REF!".to_owned(),
        base: CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    apply(&mut workbook, &ops::delete_rows("S1", 0..1))?;
    let name = workbook.names().first().ok_or("no name")?;
    assert_eq!(name.expression, "S1!#REF!");
    Ok(())
}

/// A1 and A2 hold numbers and A5 a formula that reads them and leaves a parenthesis open.
fn with_an_open_formula() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1, 0, Value::Number(2.0), None, false),
            (4, 0, Value::Number(3.0), Some("SUM(A1:A2"), false),
        ],
    )?;
    Ok(workbook)
}

#[test]
fn a_cut_is_followed_by_a_formula_that_leaves_a_parenthesis_open() -> TestResult {
    let mut workbook = with_an_open_formula()?;
    run(
        &mut workbook,
        &Clipboard::new(),
        &[
            cut(rect("S1", (0, 0), (1, 0))),
            paste(rect("S1", (0, 3), (0, 3))),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 4, 0).as_deref(),
        Some("SUM(D1:D2)")
    );
    Ok(())
}

#[test]
fn a_pasted_formula_that_leaves_a_parenthesis_open_is_moved() -> TestResult {
    let mut workbook = with_an_open_formula()?;
    run(
        &mut workbook,
        &Clipboard::new(),
        &[
            copy(rect("S1", (4, 0), (4, 0))),
            paste(rect("S1", (7, 3), (7, 3))),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 7, 3).as_deref(),
        Some("SUM(D4:D5)")
    );
    Ok(())
}

#[test]
fn renaming_a_name_reaches_a_formula_that_leaves_a_parenthesis_open() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Number(1.0), Some("SUM(nm"), false)],
    )?;
    workbook.define_name_replacing(sheetrs_core::NamedExpression {
        name: "nm".to_owned(),
        scope: None,
        expression: "1".to_owned(),
        base: CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    apply(&mut workbook, &rename_name("nm", None, "other"))?;
    assert!(cell(&workbook, 0, 0).ok_or("no cell")?.stale);
    Ok(())
}

fn shared_sheet(workbook: &mut Workbook) -> TestResult {
    let mut builder = workbook.sheet_builder("S2");
    let anchor = CellPos { row: 0, col: 1 };
    builder.load_view(
        anchor,
        &ValueRef::Number(0.0),
        Some(FormulaRef::Text("SUM(S1!A1:A5)")),
        false,
        Some(SharedMember {
            group: 0,
            anchor_covers_itself: Some(true),
        }),
    )?;
    builder.set_shared_anchor(0, anchor);
    builder.load_view(
        CellPos { row: 19, col: 1 },
        &ValueRef::Number(0.0),
        Some(FormulaRef::Shared { index: 0 }),
        false,
        Some(SharedMember {
            group: 0,
            anchor_covers_itself: None,
        }),
    )?;
    builder.finish_loaded();
    Ok(())
}

fn formula_text(workbook: &Workbook, sheet: &str, row: u32, col: u32) -> Option<String> {
    match workbook.sheet(sheet)?.get(CellPos { row, col })?.formula? {
        FormulaRef::Text(text) => Some(text.to_owned()),
        FormulaRef::Shared { .. } => None,
    }
}

#[test]
fn other_sheet_shared_written_out() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    apply(&mut workbook, &ops::delete_rows("S1", 1..3))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 1).as_deref(),
        Some("SUM('S1'!A1:A3)")
    );
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A18:A22)")
    );
    Ok(())
}

#[test]
fn failed_deletion_leaves_workbook_intact() -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.fill_array(
        CellPos { row: 0, col: 0 },
        CellPos { row: 2, col: 0 },
        "ROW(1:3)",
    )?;
    builder.finish();
    shared_sheet(&mut workbook)?;
    let result = apply(&mut workbook, &ops::delete_rows("S1", 1..2));
    assert!(matches!(result, Err(Error::ArrayFormula)));
    assert_eq!(
        formula_text(&workbook, "S2", 0, 1).as_deref(),
        Some("SUM(S1!A1:A5)")
    );
    assert_eq!(formula_text(&workbook, "S2", 19, 1), None);
    Ok(())
}

#[test]
fn span_beyond_coordinates_refused() {
    let mut workbook = Workbook::new();
    let builder = workbook.sheet_builder("S1");
    builder.finish();
    let past = RowsRef {
        sheet: "S1".to_owned(),
        first: u32::MAX,
        count: 2,
    };
    let result = apply(
        &mut workbook,
        &Operation::Delete {
            target: past.into(),
        },
    );
    assert!(matches!(result, Err(Error::SpanBeyondSheet)));
}

#[test]
fn values_replacement_of_a_shared_member_writes_it_as_a_value() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    apply(
        &mut workbook,
        &ops::to_values("S2", CellPos { row: 0, col: 1 }, CellPos { row: 0, col: 1 }),
    )?;
    assert_eq!(formula_text(&workbook, "S2", 0, 1), None);
    Ok(())
}

#[test]
fn values_replacement_of_a_shared_member_leaves_the_other_members_as_formulas() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    apply(
        &mut workbook,
        &ops::to_values("S2", CellPos { row: 0, col: 1 }, CellPos { row: 0, col: 1 }),
    )?;
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A20:A24)")
    );
    Ok(())
}

/// `S2!B1` is the anchor of a group of shared formulas that has members in three batches of columns.
fn shared_group_over_batches_of_columns() -> Result<(Workbook, CellPos), Box<dyn std::error::Error>>
{
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let mut builder = workbook.sheet_builder("S2");
    let anchor = CellPos { row: 0, col: 1 };
    builder.load_view(
        anchor,
        &ValueRef::Number(0.0),
        Some(FormulaRef::Text("SUM(S1!A1:A5)")),
        false,
        Some(SharedMember {
            group: 0,
            anchor_covers_itself: Some(true),
        }),
    )?;
    builder.set_shared_anchor(0, anchor);
    for col in [5, 21, 41] {
        builder.load_view(
            CellPos { row: 0, col },
            &ValueRef::Number(0.0),
            Some(FormulaRef::Shared { index: 0 }),
            false,
            Some(SharedMember {
                group: 0,
                anchor_covers_itself: None,
            }),
        )?;
    }
    builder.finish_loaded();
    Ok((workbook, anchor))
}

#[test]
fn values_replacement_writes_out_shared_members_in_every_batch_of_columns() -> TestResult {
    let (mut workbook, anchor) = shared_group_over_batches_of_columns()?;
    apply(&mut workbook, &ops::to_values("S2", anchor, anchor))?;
    for (col, text) in [
        (5, "SUM('S1'!E1:E5)"),
        (21, "SUM('S1'!U1:U5)"),
        (41, "SUM('S1'!AO1:AO5)"),
    ] {
        assert_eq!(formula_text(&workbook, "S2", 0, col).as_deref(), Some(text));
    }
    Ok(())
}

#[test]
fn the_group_of_shared_formulas_is_dissolved_by_values_replacement() -> TestResult {
    let (mut workbook, anchor) = shared_group_over_batches_of_columns()?;
    apply(&mut workbook, &ops::to_values("S2", anchor, anchor))?;
    assert!(!workbook.sheet("S2").ok_or("no sheet")?.has_shared_groups());
    Ok(())
}

#[test]
fn deletion_recalculates_whole_line_readers() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1, 0, Value::Number(2.0), None, false),
            (0, 1, Value::Number(3.0), Some("SUM(A:A)"), false),
        ],
    )?;
    apply(&mut workbook, &ops::delete_rows("S1", 1..2))?;
    assert!(cell(&workbook, 0, 1).ok_or("no cell")?.stale);
    Ok(())
}

fn search(text: &str, by_row: bool) -> sheetrs_ops::Search {
    sheetrs_ops::Search {
        text: text.to_owned(),
        matching: sheetrs_ops::Matching::Whole,
        case_sensitive: true,
        by_row,
        syntax: sheetrs_ops::Syntax::Text,
        look_in: sheetrs_ops::SearchIn::Values,
        filtered_rows: false,
    }
}

fn text(value: &str) -> Value {
    Value::Text(value.into())
}

fn sheet_ref() -> sheetrs_ops::Reference {
    sheetrs_ops::SheetRef {
        sheet: "S1".to_owned(),
    }
    .into()
}

fn positions(found: &[sheetrs_ops::CellsRef]) -> Vec<(u32, u32)> {
    found
        .iter()
        .map(|cell| (cell.first.row, cell.first.col))
        .collect()
}

/// `A1:A4` with the texts `abc`, `a*c`, `Straße` and `aXc`.
fn workbook_of_texts_to_search() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("abc"), None, false),
            (1, 0, text("a*c"), None, false),
            (2, 0, text("Straße"), None, false),
            (3, 0, text("aXc"), None, false),
        ],
    )?;
    Ok(workbook)
}

/// The cells of the sheet that contain `query` read with `syntax`, ignoring case.
fn found_by_syntax(
    workbook: &Workbook,
    query: &str,
    syntax: sheetrs_ops::Syntax,
    filtered_rows: bool,
) -> Result<Vec<(u32, u32)>, Error> {
    let query = sheetrs_ops::Search {
        syntax,
        filtered_rows,
        case_sensitive: false,
        matching: sheetrs_ops::Matching::Contains,
        ..search(query, false)
    };
    sheetrs_ops::find(workbook, &[sheet_ref()], &query).map(|cells| positions(&cells))
}

#[test]
fn find_reads_a_regex_pattern() -> TestResult {
    let workbook = workbook_of_texts_to_search()?;
    assert_eq!(
        found_by_syntax(&workbook, "a.c", sheetrs_ops::Syntax::Regex, false)?,
        [(0, 0), (1, 0), (3, 0)]
    );
    Ok(())
}

#[test]
fn find_reads_a_wildcard_pattern_with_an_escaped_star() -> TestResult {
    let workbook = workbook_of_texts_to_search()?;
    assert_eq!(
        found_by_syntax(&workbook, "a\\*c", sheetrs_ops::Syntax::Wildcards, false)?,
        [(1, 0)]
    );
    Ok(())
}

#[test]
fn find_reads_a_question_mark_as_any_one_character() -> TestResult {
    let workbook = workbook_of_texts_to_search()?;
    assert_eq!(
        found_by_syntax(&workbook, "a?c", sheetrs_ops::Syntax::Wildcards, false)?,
        [(0, 0), (1, 0), (3, 0)]
    );
    Ok(())
}

#[test]
fn find_folds_the_sharp_s_of_a_text_search() -> TestResult {
    let workbook = workbook_of_texts_to_search()?;
    assert_eq!(
        found_by_syntax(&workbook, "SS", sheetrs_ops::Syntax::Text, false)?,
        [(2, 0)]
    );
    Ok(())
}

#[test]
fn find_with_a_regex_that_does_not_compile_finds_nothing() -> TestResult {
    let workbook = workbook_of_texts_to_search()?;
    assert_eq!(
        found_by_syntax(&workbook, "[", sheetrs_ops::Syntax::Regex, false)?,
        []
    );
    Ok(())
}

#[test]
fn find_skips_filtered_rows() -> TestResult {
    let mut workbook = workbook_of_texts_to_search()?;
    let filtered = LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    };
    workbook.replace_row_attrs(0, 1, 1, &filtered)?;
    assert_eq!(
        found_by_syntax(&workbook, "a?c", sheetrs_ops::Syntax::Wildcards, false)?,
        [(0, 0), (3, 0)]
    );
    Ok(())
}

#[test]
fn find_includes_filtered_rows_when_asked() -> TestResult {
    let mut workbook = workbook_of_texts_to_search()?;
    let filtered = LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    };
    workbook.replace_row_attrs(0, 1, 1, &filtered)?;
    assert_eq!(
        found_by_syntax(&workbook, "a?c", sheetrs_ops::Syntax::Wildcards, true)?,
        [(0, 0), (1, 0), (3, 0)]
    );
    Ok(())
}

#[test]
fn replacing_regex_expands_match_groups_and_escapes() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, text("abc"), None, false)])?;
    let query = sheetrs_ops::Search {
        syntax: sheetrs_ops::Syntax::Regex,
        matching: sheetrs_ops::Matching::Contains,
        ..search("(a)(b)", false)
    };
    replace(
        &mut workbook,
        &query,
        "$2$1|&|$9|$10|\\t|\\&|\\\\&|\\n|$$",
        sheetrs_ops::SearchIn::Values,
    )?;
    assert_eq!(
        cell(&workbook, 0, 0).ok_or("gone")?.value,
        text("ba|ab||a0|\t|&|&|\\n|$$c")
    );
    Ok(())
}

#[test]
fn find_visits_column_major_unless_row() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 1, text("x"), None, false),
            (1, 0, text("x"), None, false),
            (1, 1, text("x"), None, false),
            (0, 0, text("y"), None, false),
        ],
    )?;
    let by_column = sheetrs_ops::find(&workbook, &[sheet_ref()], &search("x", false))?;
    assert_eq!(positions(&by_column), [(1, 0), (0, 1), (1, 1)]);
    let by_row = sheetrs_ops::find(&workbook, &[sheet_ref()], &search("x", true))?;
    assert_eq!(positions(&by_row), [(0, 1), (1, 0), (1, 1)]);
    Ok(())
}

#[test]
fn find_reports_a_cell_once_in_the_order_of_the_scope() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("x"), None, false),
            (0, 1, text("x"), None, false),
            (5, 5, text("x"), None, false),
        ],
    )?;
    let cells = |row: u32, col: u32| -> sheetrs_ops::Reference {
        sheetrs_ops::CellsRef {
            sheet: "S1".to_owned(),
            first: CellPos { row, col },
            last: CellPos { row, col },
        }
        .into()
    };
    let scope = [cells(5, 5), cells(0, 1), cells(5, 5)];
    let found = sheetrs_ops::find(&workbook, &scope, &search("x", false))?;
    assert_eq!(positions(&found), [(5, 5), (0, 1)]);
    Ok(())
}

/// `A1:A3` with `Total`, `total sales` and the number 1.
fn workbook_of_totals() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("Total"), None, false),
            (1, 0, text("total sales"), None, false),
            (2, 0, Value::Number(1.0), None, false),
        ],
    )?;
    Ok(workbook)
}

#[test]
fn find_matches_the_case_of_a_whole_cell_when_asked() -> TestResult {
    let workbook = workbook_of_totals()?;
    let query = search("total", false);
    assert_eq!(
        positions(&sheetrs_ops::find(&workbook, &[sheet_ref()], &query)?),
        []
    );
    Ok(())
}

#[test]
fn find_matches_a_whole_cell_without_case() -> TestResult {
    let workbook = workbook_of_totals()?;
    let mut query = search("total", false);
    query.case_sensitive = false;
    assert_eq!(
        positions(&sheetrs_ops::find(&workbook, &[sheet_ref()], &query)?),
        [(0, 0)]
    );
    Ok(())
}

#[test]
fn find_matches_a_part_of_a_cell_without_case() -> TestResult {
    let workbook = workbook_of_totals()?;
    let mut query = search("total", false);
    query.case_sensitive = false;
    query.matching = sheetrs_ops::Matching::Contains;
    assert_eq!(
        positions(&sheetrs_ops::find(&workbook, &[sheet_ref()], &query)?),
        [(0, 0), (1, 0)]
    );
    Ok(())
}

#[test]
fn find_in_a_missing_sheet_errors() {
    let workbook = Workbook::new();
    assert!(matches!(
        sheetrs_ops::find(&workbook, &[sheet_ref()], &search("x", false)),
        Err(Error::NoSuchSheet(_))
    ));
}

#[test]
fn find_in_a_missing_name_errors() {
    let workbook = Workbook::new();
    let name = sheetrs_ops::NameRef {
        name: "n".to_owned(),
        sheet: None,
    }
    .into();
    assert!(matches!(
        sheetrs_ops::find(&workbook, &[name], &search("x", false)),
        Err(Error::NoSuchName(_))
    ));
}

/// Two sheets with a text in each cell of `A1:B2`, and the names that `names` gives, as (name,
/// scope, expression in XLSX).
fn named_book(
    names: &[(&str, Option<usize>, &str)],
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    for sheet in ["S1", "S2"] {
        let mut builder = workbook.sheet_builder(sheet);
        for (row, col) in [(0, 0), (0, 1), (1, 0), (1, 1)] {
            builder.set(
                CellPos { row, col },
                &Cell {
                    value: text("x"),
                    formula: None,
                    stale: false,
                },
            )?;
        }
        builder.finish();
    }
    for (name, scope, expression) in names {
        workbook.define_name(sheetrs_core::NamedExpression {
            name: (*name).to_owned(),
            scope: *scope,
            expression: (*expression).to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }
    Ok(workbook)
}

fn name_ref(name: &str, scope: Option<&str>) -> sheetrs_ops::Reference {
    sheetrs_ops::NameRef {
        name: name.to_owned(),
        sheet: scope.map(str::to_owned),
    }
    .into()
}

/// A name of the workbook that points at `S2!A1:A2` and one of the sheet `S1`, with the same name, that points at
/// `S1!B1:B2`.
fn book_with_a_name_in_two_scopes() -> Result<Workbook, Box<dyn std::error::Error>> {
    named_book(&[
        ("block", None, "S2!$A$1:$A$2"),
        ("block", Some(0), "S1!$B$1:$B$2"),
    ])
}

#[test]
fn find_visits_the_range_of_a_name_of_the_workbook() -> TestResult {
    let workbook = book_with_a_name_in_two_scopes()?;
    let reference = name_ref("BLOCK", None);
    let found = sheetrs_ops::find(
        &workbook,
        std::slice::from_ref(&reference),
        &search("x", false),
    )?;
    assert_eq!(positions(&found), [(0, 0), (1, 0)]);
    Ok(())
}

#[test]
fn find_visits_the_range_of_a_name_of_a_sheet_and_not_the_one_of_the_workbook() -> TestResult {
    let workbook = book_with_a_name_in_two_scopes()?;
    let reference = name_ref("block", Some("S1"));
    let found = sheetrs_ops::find(
        &workbook,
        std::slice::from_ref(&reference),
        &search("x", false),
    )?;
    assert_eq!(positions(&found), [(0, 1), (1, 1)]);
    Ok(())
}

#[test]
fn find_keeps_the_order_of_a_scope_that_has_a_name_and_a_cell() -> TestResult {
    let workbook = book_with_a_name_in_two_scopes()?;
    let scope = [name_ref("block", None), cell_at("S1", 0, 0)];
    let cells = sheetrs_ops::find(&workbook, &scope, &search("x", false))?;
    assert_eq!(cells[0].sheet, "S2");
    assert_eq!(positions(&cells), [(0, 0), (1, 0), (0, 0)]);
    Ok(())
}

fn book_with_one_name_per_scope() -> Result<Workbook, Box<dyn std::error::Error>> {
    named_book(&[
        ("only_global", None, "S1!$A$1"),
        ("only_sheet", Some(0), "S1!$A$1"),
    ])
}

#[test]
fn name_lookup_own_scope_only() -> TestResult {
    let workbook = book_with_one_name_per_scope()?;
    for reference in [
        name_ref("only_global", Some("S1")),
        name_ref("only_sheet", None),
        name_ref("absent", None),
    ] {
        assert!(matches!(
            sheetrs_ops::find(&workbook, &[reference], &search("x", false)),
            Err(Error::NoSuchName(_))
        ));
    }
    Ok(())
}

#[test]
fn a_name_of_a_missing_sheet_is_a_missing_sheet() -> TestResult {
    let workbook = book_with_one_name_per_scope()?;
    assert!(matches!(
        sheetrs_ops::find(
            &workbook,
            &[name_ref("only_sheet", Some("Nope"))],
            &search("x", false)
        ),
        Err(Error::NoSuchSheet(_))
    ));
    Ok(())
}

#[test]
fn non_reference_name_refused() -> TestResult {
    let workbook = named_book(&[
        ("areas", None, "(S1!$A$1,S1!$B$1)"),
        ("formula", None, "SUM(S1!$A$1:$A$2)"),
        ("constant", None, "5"),
        ("lost", None, "#REF!"),
        ("missing_sheet", None, "Nope!$A$1"),
        ("other", None, "areas"),
    ])?;
    for name in [
        "areas",
        "formula",
        "constant",
        "lost",
        "missing_sheet",
        "other",
    ] {
        assert!(
            matches!(
                sheetrs_ops::find(&workbook, &[name_ref(name, None)], &search("x", false)),
                Err(Error::NotARange(_))
            ),
            "{name}"
        );
    }
    Ok(())
}

#[test]
fn a_run_of_sheets_takes_a_bare_reference_in_the_first_sheet() -> TestResult {
    let workbook = named_book(&[("run", None, "S1:S2!$A$1:$A$2"), ("bare", Some(1), "B2")])?;
    for (reference, expected) in [
        (name_ref("run", None), vec![(0, 0), (1, 0)]),
        (name_ref("bare", Some("S2")), vec![(1, 1)]),
    ] {
        let cells = sheetrs_ops::find(&workbook, &[reference], &search("x", false))?;
        assert!(cells.iter().all(|found| found.sheet == "S1"));
        assert_eq!(positions(&cells), expected);
    }
    Ok(())
}

#[test]
fn clearing_a_name_of_another_sheet_empties_its_range() -> TestResult {
    let mut workbook = named_book(&[("block", None, "S2!$A$1:$B$1")])?;
    apply(
        &mut workbook,
        &Operation::Clear {
            target: (name_ref("block", None)).into(),
            notes: Notes::Keep,
        },
    )?;
    let value = |sheet: &str, row: u32, col: u32| {
        workbook
            .sheet(sheet)
            .and_then(|view| {
                view.get(CellPos { row, col })
                    .map(|cell| cell.to_cell().value)
            })
            .unwrap_or(Value::Empty)
    };
    assert_eq!(value("S2", 0, 0), Value::Empty);
    assert_eq!(value("S2", 0, 1), Value::Empty);
    Ok(())
}

#[test]
fn clearing_a_name_leaves_the_neighbors_and_the_other_sheet() -> TestResult {
    let mut workbook = named_book(&[("block", None, "S2!$A$1:$B$1")])?;
    apply(
        &mut workbook,
        &Operation::Clear {
            target: (name_ref("block", None)).into(),
            notes: Notes::Keep,
        },
    )?;
    let value = |sheet: &str, row: u32, col: u32| {
        workbook
            .sheet(sheet)
            .and_then(|view| {
                view.get(CellPos { row, col })
                    .map(|cell| cell.to_cell().value)
            })
            .unwrap_or(Value::Empty)
    };
    assert_eq!(value("S2", 1, 0), text("x"));
    assert_eq!(value("S1", 0, 0), text("x"));
    Ok(())
}

fn clear_of(sources: Vec<sheetrs_ops::Refs>) -> Operation {
    Operation::Clear {
        target: sheetrs_ops::Refs::Many(sources),
        notes: Notes::Keep,
    }
}

fn values_of(sources: Vec<sheetrs_ops::Refs>) -> Operation {
    Operation::ToValues {
        target: sheetrs_ops::Refs::Many(sources),
    }
}

fn from_references(references: Vec<sheetrs_ops::Reference>) -> sheetrs_ops::Refs {
    sheetrs_ops::Refs::of(references)
}

#[test]
fn a_selection_with_a_name_that_is_not_a_range_is_refused_before_clearing() -> TestResult {
    let mut workbook = named_book(&[("block", None, "S1!$A$1:$A$2"), ("lost", None, "#REF!")])?;
    let clipboard = Clipboard::new();
    let before = workbook.fingerprint();
    let refused = sheetrs_ops::apply(
        &mut workbook,
        &clear_of(vec![from_references(vec![
            name_ref("block", None),
            name_ref("lost", None),
        ])]),
        sheetrs_ops::Clock::Local,
        &clipboard,
    );
    assert!(matches!(refused, Err(Error::NotARange(_))));
    assert_eq!(workbook.fingerprint(), before);
    Ok(())
}

#[test]
fn a_selection_clears_the_range_of_a_name() -> TestResult {
    let mut workbook = named_book(&[("block", None, "S1!$A$1:$A$2"), ("lost", None, "#REF!")])?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut workbook,
        &clear_of(vec![from_references(vec![name_ref("block", None)])]),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    let value =
        |row: u32, col: u32| cell(&workbook, row, col).map_or(Value::Empty, |held| held.value);
    assert_eq!(value(0, 0), Value::Empty);
    assert_eq!(value(1, 0), Value::Empty);
    Ok(())
}

#[test]
fn a_selection_that_clears_a_name_leaves_its_neighbor() -> TestResult {
    let mut workbook = named_book(&[("block", None, "S1!$A$1:$A$2"), ("lost", None, "#REF!")])?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut workbook,
        &clear_of(vec![from_references(vec![name_ref("block", None)])]),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    let value =
        |row: u32, col: u32| cell(&workbook, row, col).map_or(Value::Empty, |held| held.value);
    assert_eq!(value(0, 1), text("x"));
    Ok(())
}

#[test]
fn replacing_name_changes_range() -> TestResult {
    let mut workbook = named_book(&[("block", None, "S2!$A$1:$A$2")])?;
    let changed = replace_in(
        &mut workbook,
        &[name_ref("block", None)],
        &search("x", false),
        "y",
        sheetrs_ops::SearchIn::Formulas,
    )?;
    assert_eq!(changed, 2);
    let at = |sheet: &str, row: u32| {
        workbook.sheet(sheet).and_then(|view| {
            view.get(CellPos { row, col: 0 })
                .map(|cell| cell.to_cell().value)
        })
    };
    assert_eq!(at("S2", 0), Some(text("y")));
    assert_eq!(at("S2", 1), Some(text("y")));
    Ok(())
}

#[test]
fn replacing_in_a_name_leaves_the_other_sheet() -> TestResult {
    let mut workbook = named_book(&[("block", None, "S2!$A$1:$A$2")])?;
    replace_in(
        &mut workbook,
        &[name_ref("block", None)],
        &search("x", false),
        "y",
        sheetrs_ops::SearchIn::Formulas,
    )?;
    let at = |sheet: &str, row: u32| {
        workbook.sheet(sheet).and_then(|view| {
            view.get(CellPos { row, col: 0 })
                .map(|cell| cell.to_cell().value)
        })
    };
    assert_eq!(at("S1", 0), Some(text("x")));
    Ok(())
}

/// `x` in `A1`, `D1` and `D5`.
fn workbook_of_three_scattered_texts() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("x"), None, false),
            (0, 3, text("x"), None, false),
            (4, 3, text("x"), None, false),
        ],
    )?;
    Ok(workbook)
}

fn find_positions(
    workbook: &Workbook,
    target: sheetrs_ops::Reference,
    query: &sheetrs_ops::Search,
) -> Result<Vec<(u32, u32)>, Error> {
    sheetrs_ops::find(workbook, &[target], query).map(|cells| positions(&cells))
}

#[test]
fn find_covers_the_cells_of_a_column() -> TestResult {
    let workbook = workbook_of_three_scattered_texts()?;
    let column = sheetrs_ops::ColumnsRef {
        sheet: "S1".to_owned(),
        first: 3,
        count: 1,
    }
    .into();
    assert_eq!(
        find_positions(&workbook, column, &search("x", false))?,
        [(0, 3), (4, 3)]
    );
    Ok(())
}

#[test]
fn find_covers_nothing_in_a_run_of_no_columns() -> TestResult {
    let workbook = workbook_of_three_scattered_texts()?;
    let none = sheetrs_ops::ColumnsRef {
        sheet: "S1".to_owned(),
        first: 3,
        count: 0,
    }
    .into();
    assert_eq!(find_positions(&workbook, none, &search("x", false))?, []);
    Ok(())
}

#[test]
fn find_covers_the_cells_of_a_row() -> TestResult {
    let workbook = workbook_of_three_scattered_texts()?;
    let rows = sheetrs_ops::RowsRef {
        sheet: "S1".to_owned(),
        first: 4,
        count: 1,
    }
    .into();
    assert_eq!(
        find_positions(&workbook, rows, &search("x", false))?,
        [(4, 3)]
    );
    Ok(())
}

#[test]
fn find_covers_the_lines_between_swapped_corners() -> TestResult {
    let workbook = workbook_of_three_scattered_texts()?;
    let swapped = sheetrs_ops::CellsRef {
        sheet: "S1".to_owned(),
        first: CellPos { row: 4, col: 3 },
        last: CellPos { row: 0, col: 0 },
    }
    .into();
    assert_eq!(
        find_positions(&workbook, swapped, &search("x", false))?,
        [(0, 0), (0, 3), (4, 3)]
    );
    Ok(())
}

#[test]
fn find_with_an_empty_text_finds_nothing() -> TestResult {
    let workbook = workbook_of_three_scattered_texts()?;
    assert_eq!(
        find_positions(&workbook, sheet_ref(), &search("", false))?,
        []
    );
    Ok(())
}

/// `A1:A3`, `B1` and `C1` with the style 5, where `A3` and `B1` are formulas that read `A1`, with `A1:A3` cleared.
fn workbook_with_a_cleared_range() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    for (row, col, value, formula) in [
        (0, 0, Value::Number(1.0), None),
        (1, 0, text("x"), None),
        (2, 0, Value::Number(2.0), Some("A1*2")),
        (0, 1, Value::Number(2.0), Some("A1+1")),
        (0, 2, Value::Number(7.0), None),
    ] {
        let pos = CellPos { row, col };
        builder.set(
            pos,
            &Cell {
                value,
                formula: formula.map(|text: &str| Formula::Text(text.to_owned())),
                stale: false,
            },
        )?;
        builder.set_cell_style(pos, 5);
    }
    builder.finish();
    apply(
        &mut workbook,
        &Operation::Clear {
            target: sheetrs_ops::CellsRef {
                sheet: "S1".to_owned(),
                first: CellPos { row: 0, col: 0 },
                last: CellPos { row: 2, col: 0 },
            }
            .into(),
            notes: Notes::Keep,
        },
    )?;
    Ok(workbook)
}

#[test]
fn clearing_a_range_empties_its_values_and_formulas() -> TestResult {
    let workbook = workbook_with_a_cleared_range()?;
    for row in 0..3 {
        let emptied = cell(&workbook, row, 0).ok_or("the cell is gone")?;
        assert_eq!(emptied.value, Value::Empty);
        assert_eq!(emptied.formula, None);
    }
    Ok(())
}

#[test]
fn clearing_a_range_calculates_again_the_formula_that_read_it() -> TestResult {
    let workbook = workbook_with_a_cleared_range()?;
    let reader = cell(&workbook, 0, 1).ok_or("the cell is gone")?;
    assert!(reader.stale);
    Ok(())
}

#[test]
fn clearing_a_range_keeps_the_style_of_its_cells() -> TestResult {
    let workbook = workbook_with_a_cleared_range()?;
    let styled = workbook
        .sheet("S1")
        .ok_or("no sheet")?
        .styled_cells()
        .filter(|(_, style)| *style == 5)
        .count();
    assert_eq!(styled, 5);
    Ok(())
}

#[test]
fn clearing_a_range_leaves_the_cells_outside_it() -> TestResult {
    let workbook = workbook_with_a_cleared_range()?;
    assert_eq!(
        cell(&workbook, 0, 2).ok_or("the cell is gone")?.value,
        Value::Number(7.0)
    );
    Ok(())
}

#[test]
fn clearing_a_missing_sheet_is_reported() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let clear = Operation::Clear {
        target: sheetrs_ops::SheetRef {
            sheet: "Other".to_owned(),
        }
        .into(),
        notes: Notes::Keep,
    };
    assert!(matches!(
        apply(&mut workbook, &clear),
        Err(Error::NoSuchSheet(_))
    ));
    Ok(())
}

#[test]
fn clearing_cells_of_a_missing_sheet_is_reported() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let cells = clear_cells(
        "Other",
        CellPos { row: 0, col: 0 },
        CellPos { row: 0, col: 0 },
    );
    assert!(matches!(
        apply(&mut workbook, &cells),
        Err(Error::NoSuchSheet(_))
    ));
    Ok(())
}

fn clear_cells(sheet: &str, first: CellPos, last: CellPos) -> Operation {
    Operation::Clear {
        target: sheetrs_ops::CellsRef {
            sheet: sheet.to_owned(),
            first,
            last,
        }
        .into(),
        notes: Notes::Keep,
    }
}

#[test]
fn clearing_marks_other_sheets_stale() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let mut builder = workbook.sheet_builder("S2");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(2.0),
            formula: Some(Formula::Text("S1!A1+1".to_owned())),
            stale: false,
        },
    )?;
    builder.finish();
    apply(
        &mut workbook,
        &clear_cells("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 }),
    )?;
    let reader = workbook
        .sheet("S2")
        .and_then(|view| view.get(CellPos { row: 0, col: 0 }))
        .ok_or("no cell")?;
    assert!(reader.stale);
    Ok(())
}

/// An array formula over `A1:A3`.
fn workbook_with_an_array_of_three_rows() -> Result<Workbook, Box<dyn std::error::Error>> {
    make_workbook_with_lone_array((0, 0), (2, 0))
}

#[test]
fn clearing_part_of_an_array_changes_nothing() -> TestResult {
    let mut workbook = workbook_with_an_array_of_three_rows()?;
    let before = workbook.fingerprint();
    apply(
        &mut workbook,
        &clear_cells("S1", CellPos { row: 0, col: 0 }, CellPos { row: 1, col: 0 }),
    )?;
    assert_eq!(workbook.fingerprint(), before);
    Ok(())
}

#[test]
fn clearing_a_whole_array_removes_it() -> TestResult {
    let mut workbook = workbook_with_an_array_of_three_rows()?;
    apply(
        &mut workbook,
        &clear_cells("S1", CellPos { row: 0, col: 0 }, CellPos { row: 2, col: 0 }),
    )?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(view.array_areas().len(), 0);
    Ok(())
}

fn clear_lines(reference: sheetrs_ops::Reference) -> Operation {
    Operation::Clear {
        target: reference.into(),
        notes: Notes::Keep,
    }
}

#[test]
fn clearing_a_row_empties_its_cells() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, text("x"), None, false)])?;
    apply(
        &mut workbook,
        &clear_lines(
            sheetrs_ops::RowsRef {
                sheet: "S1".to_owned(),
                first: 0,
                count: 1,
            }
            .into(),
        ),
    )?;
    assert_eq!(cell(&workbook, 0, 0).ok_or("gone")?.value, Value::Empty);
    Ok(())
}

#[test]
fn clearing_a_column_empties_its_cells() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(3, 2, text("y"), None, false)])?;
    apply(
        &mut workbook,
        &clear_lines(
            sheetrs_ops::ColumnsRef {
                sheet: "S1".to_owned(),
                first: 2,
                count: 1,
            }
            .into(),
        ),
    )?;
    assert_eq!(cell(&workbook, 3, 2).ok_or("gone")?.value, Value::Empty);
    Ok(())
}

#[test]
fn clearing_the_anchor_of_a_shared_formula_keeps_the_others_readable() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, text("x"), None, false)])?;
    shared_sheet(&mut workbook)?;
    apply(
        &mut workbook,
        &clear_cells("S2", CellPos { row: 0, col: 1 }, CellPos { row: 0, col: 1 }),
    )?;
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A20:A24)")
    );
    Ok(())
}

fn name_of(name: &str, scope: Option<usize>) -> sheetrs_core::NamedExpression {
    sheetrs_core::NamedExpression {
        name: name.to_owned(),
        scope,
        expression: "S1!$A$1".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    }
}

/// `B1` reads the name `G` and `C1` reads `A1`, with `G` defined for the workbook and for the sheet `S1`.
fn workbook_with_a_name_in_two_scopes() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 1, Value::Number(2.0), Some("G+1"), false),
            (0, 2, Value::Number(2.0), Some("A1+1"), false),
        ],
    )?;
    workbook.define_name(name_of("G", None));
    workbook.define_name(name_of("G", Some(0)));
    Ok(workbook)
}

fn delete_g(sheet: Option<&str>) -> Operation {
    Operation::delete_name(sheetrs_ops::NameRef {
        name: "g".to_owned(),
        sheet: sheet.map(str::to_owned),
    })
}

#[test]
fn deleting_a_name_of_a_sheet_keeps_the_one_of_the_workbook() -> TestResult {
    let mut workbook = workbook_with_a_name_in_two_scopes()?;
    apply(&mut workbook, &delete_g(Some("S1")))?;
    assert_eq!(workbook.names().len(), 1);
    assert_eq!(workbook.names()[0].scope, None);
    Ok(())
}

#[test]
fn deleting_a_name_of_the_workbook_keeps_the_one_of_a_sheet() -> TestResult {
    let mut workbook = workbook_with_a_name_in_two_scopes()?;
    apply(&mut workbook, &delete_g(None))?;
    assert_eq!(workbook.names().len(), 1);
    assert_eq!(workbook.names()[0].scope, Some(0));
    Ok(())
}

#[test]
fn deleting_a_name_calculates_again_only_the_formulas_that_read_it() -> TestResult {
    let mut workbook = workbook_with_a_name_in_two_scopes()?;
    apply(&mut workbook, &delete_g(Some("S1")))?;
    assert!(cell(&workbook, 0, 1).ok_or("gone")?.stale);
    assert!(!cell(&workbook, 0, 2).ok_or("gone")?.stale);
    Ok(())
}

#[test]
fn deleting_a_name_writes_it_in_lower_case_in_the_formulas_that_used_it() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 1, Value::Number(2.0), Some("MyName+1"), false),
            (
                1,
                1,
                Value::Number(2.0),
                Some("SUM(MYNAME)+Other_One"),
                false,
            ),
        ],
    )?;
    workbook.define_name(name_of("MyName", None));
    apply(
        &mut workbook,
        &Operation::delete_name(sheetrs_ops::NameRef {
            name: "myname".to_owned(),
            sheet: None,
        }),
    )?;
    let text = |row: u32| {
        cell(&workbook, row, 1)
            .and_then(|found| found.formula)
            .map(|formula| format!("{formula:?}"))
    };
    assert_eq!(text(0).as_deref(), Some("Text(\"myname+1\")"));
    Ok(())
}

#[test]
fn a_name_that_was_never_defined_is_in_lower_case_in_a_formula_that_is_written_again() -> TestResult
{
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 1, Value::Number(2.0), Some("MyName+1"), false),
            (
                1,
                1,
                Value::Number(2.0),
                Some("SUM(MYNAME)+Other_One"),
                false,
            ),
        ],
    )?;
    workbook.define_name(name_of("MyName", None));
    apply(
        &mut workbook,
        &Operation::delete_name(sheetrs_ops::NameRef {
            name: "myname".to_owned(),
            sheet: None,
        }),
    )?;
    let text = |row: u32| {
        cell(&workbook, row, 1)
            .and_then(|found| found.formula)
            .map(|formula| format!("{formula:?}"))
    };
    // A name that was never defined is in lower case in a formula that is written again, as in the oracle.
    assert_eq!(text(1).as_deref(), Some("Text(\"SUM(myname)+other_one\")"));
    Ok(())
}

fn workbook_with_a_reader_of_a_name() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 1, Value::Number(2.0), Some("G+1"), false)],
    )?;
    Ok(workbook)
}

#[test]
fn deleting_a_missing_name_is_reported() -> TestResult {
    let mut workbook = workbook_with_a_reader_of_a_name()?;
    assert!(matches!(
        apply(&mut workbook, &delete_g(None)),
        Err(Error::NoSuchName(_))
    ));
    Ok(())
}

#[test]
fn deleting_a_name_of_a_missing_sheet_is_reported() -> TestResult {
    let mut workbook = workbook_with_a_reader_of_a_name()?;
    assert!(matches!(
        apply(&mut workbook, &delete_g(Some("Other"))),
        Err(Error::NoSuchSheet(_))
    ));
    Ok(())
}

#[test]
fn a_refused_name_deletion_changes_nothing() -> TestResult {
    let mut workbook = workbook_with_a_reader_of_a_name()?;
    let before = workbook.fingerprint();
    let _ = apply(&mut workbook, &delete_g(None));
    let _ = apply(&mut workbook, &delete_g(Some("Other")));
    assert_eq!(workbook.fingerprint(), before);
    assert!(!cell(&workbook, 0, 1).is_some_and(|reader| reader.stale));
    Ok(())
}

fn add_name(name: &str, sheet: Option<&str>) -> Operation {
    Operation::AddName {
        target: sheetrs_ops::NameRef {
            name: name.to_owned(),
            sheet: sheet.map(str::to_owned),
        },
        expression: "S1!$A$1".to_owned(),
    }
}

fn workbook_with_a_reader_of_a_name_and_one_of_a_cell()
-> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 1, Value::Number(2.0), Some("G+1"), false),
            (0, 2, Value::Number(2.0), Some("A1+1"), false),
        ],
    )?;
    Ok(workbook)
}

#[test]
fn adding_a_name_stores_its_expression() -> TestResult {
    let mut workbook = workbook_with_a_reader_of_a_name_and_one_of_a_cell()?;
    apply(&mut workbook, &add_name("G", None))?;
    assert_eq!(workbook.names().len(), 1);
    assert_eq!(workbook.names()[0].expression, "S1!$A$1");
    Ok(())
}

#[test]
fn adding_a_name_calculates_again_only_the_formulas_that_read_it() -> TestResult {
    let mut workbook = workbook_with_a_reader_of_a_name_and_one_of_a_cell()?;
    apply(&mut workbook, &add_name("G", None))?;
    assert!(cell(&workbook, 0, 1).ok_or("gone")?.stale);
    assert!(!cell(&workbook, 0, 2).ok_or("gone")?.stale);
    Ok(())
}

#[test]
fn the_same_name_in_the_scope_of_a_sheet_is_another_name() -> TestResult {
    let mut workbook = workbook_with_a_reader_of_a_name_and_one_of_a_cell()?;
    apply(&mut workbook, &add_name("G", None))?;
    apply(&mut workbook, &add_name("g", Some("S1")))?;
    assert_eq!(workbook.names().len(), 2);
    Ok(())
}

fn workbook_with_the_name_total() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    apply(&mut workbook, &add_name("Total", None))?;
    Ok(workbook)
}

#[test]
fn a_name_that_exists_is_refused_and_the_names_stay() -> TestResult {
    let mut workbook = workbook_with_the_name_total()?;
    let before = workbook.names().to_vec();
    assert!(matches!(
        apply(&mut workbook, &add_name("TOTAL", None)),
        Err(Error::NameExists(_))
    ));
    assert_eq!(workbook.names(), before);
    Ok(())
}

#[test]
fn an_invalid_name_is_refused_and_the_names_stay() -> TestResult {
    let mut workbook = workbook_with_the_name_total()?;
    let before = workbook.names().to_vec();
    for invalid in ["", "a b", "A1"] {
        assert!(
            matches!(
                apply(&mut workbook, &add_name(invalid, None)),
                Err(Error::InvalidName { .. })
            ),
            "{invalid:?}"
        );
    }
    assert_eq!(workbook.names(), before);
    assert!(!cell(&workbook, 0, 0).ok_or("gone")?.stale);
    Ok(())
}

#[test]
fn a_name_of_a_missing_sheet_is_refused_and_the_names_stay() -> TestResult {
    let mut workbook = workbook_with_the_name_total()?;
    let before = workbook.names().to_vec();
    assert!(matches!(
        apply(&mut workbook, &add_name("n", Some("Other"))),
        Err(Error::NoSuchSheet(_))
    ));
    assert_eq!(workbook.names(), before);
    Ok(())
}

#[test]
fn sources_of_a_selection_add_up() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1, 1, Value::Number(2.0), None, false),
            (2, 2, Value::Number(3.0), None, false),
        ],
    )?;
    sheetrs_ops::apply(
        &mut workbook,
        &clear_of(vec![
            from_references(vec![cell_at("S1", 0, 0)]),
            from_references(vec![cell_at("S1", 2, 2)]),
        ]),
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    )?;
    assert_eq!(cell(&workbook, 0, 0).ok_or("gone")?.value, Value::Empty);
    assert_eq!(
        cell(&workbook, 1, 1).ok_or("gone")?.value,
        Value::Number(2.0)
    );
    assert_eq!(cell(&workbook, 2, 2).ok_or("gone")?.value, Value::Empty);
    Ok(())
}

#[test]
fn selection_converts_formulas_values() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(3.0), Some("1+2"), false),
            (1, 0, Value::Number(4.0), Some("2+2"), false),
        ],
    )?;
    sheetrs_ops::apply(
        &mut workbook,
        &values_of(vec![from_references(vec![cell_at("S1", 0, 0)])]),
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    )?;
    assert_eq!(cell(&workbook, 0, 0).ok_or("gone")?.formula, None);
    assert_eq!(
        cell(&workbook, 1, 0).ok_or("gone")?.formula,
        Some(Formula::Text("2+2".to_owned()))
    );
    Ok(())
}

fn cell_at(sheet: &str, row: u32, col: u32) -> sheetrs_ops::Reference {
    sheetrs_ops::CellsRef {
        sheet: sheet.to_owned(),
        first: CellPos { row, col },
        last: CellPos { row, col },
    }
    .into()
}

#[test]
fn unclearable_selection_changes_nothing() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, text("x"), None, false)])?;
    let name = sheetrs_ops::NameRef {
        name: "n".to_owned(),
        sheet: None,
    };
    let result = sheetrs_ops::apply(
        &mut workbook,
        &clear_of(vec![from_references(vec![
            cell_at("S1", 0, 0),
            name.into(),
        ])]),
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    );
    assert!(matches!(result, Err(Error::NoSuchName(_))));
    assert_eq!(
        cell(&workbook, 0, 0).ok_or("gone")?.value,
        Value::Text("x".into())
    );
    Ok(())
}

#[test]
fn plan_calculates_before_values_conversion() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Number(0.0), Some("1+2"), true)],
    )?;
    sheetrs_ops::execute(
        &mut workbook,
        &[values_of(vec![from_references(vec![cell_at("S1", 0, 0)])])],
        sheetrs_calc::Clock::Fixed(45_000.0),
        &sheetrs_ops::Clipboard::new(),
    )?;
    let converted = cell(&workbook, 0, 0).ok_or("gone")?;
    assert_eq!(converted.formula, None);
    assert_eq!(converted.value, Value::Number(3.0));
    Ok(())
}

fn replace(
    workbook: &mut Workbook,
    query: &sheetrs_ops::Search,
    replacement: &str,
    mode: sheetrs_ops::SearchIn,
) -> Result<usize, Error> {
    replace_in(workbook, &[sheet_ref()], query, replacement, mode)
}

/// [`sheetrs_ops::find_replace`] of `query` looking at `mode`.
fn replace_in(
    workbook: &mut Workbook,
    within: &[sheetrs_ops::Reference],
    query: &sheetrs_ops::Search,
    replacement: &str,
    mode: sheetrs_ops::SearchIn,
) -> Result<usize, Error> {
    let query = sheetrs_ops::Search {
        look_in: mode,
        ..query.clone()
    };
    sheetrs_ops::find_replace(
        workbook,
        within,
        &query,
        replacement,
        sheetrs_calc::Clock::Fixed(0.0),
    )
}

#[test]
fn replacing_a_part_replaces_every_occurrence_in_every_cell() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("Foo foo"), None, false),
            (1, 0, text("foo"), None, false),
            (2, 0, text("other"), None, false),
        ],
    )?;
    let mut query = search("foo", false);
    query.case_sensitive = false;
    query.matching = sheetrs_ops::Matching::Contains;
    let count = replace(&mut workbook, &query, "x", sheetrs_ops::SearchIn::Values)?;
    assert_eq!(count, 2);
    assert_eq!(cell(&workbook, 0, 0).ok_or("gone")?.value, text("x x"));
    Ok(())
}

#[test]
fn replacing_a_part_leaves_the_cells_that_do_not_match() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("Foo foo"), None, false),
            (1, 0, text("foo"), None, false),
            (2, 0, text("other"), None, false),
        ],
    )?;
    let mut query = search("foo", false);
    query.case_sensitive = false;
    query.matching = sheetrs_ops::Matching::Contains;
    replace(&mut workbook, &query, "x", sheetrs_ops::SearchIn::Values)?;
    assert_eq!(cell(&workbook, 2, 0).ok_or("gone")?.value, text("other"));
    Ok(())
}

#[test]
fn replacing_a_whole_cell_replaces_the_cell_that_is_the_text() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("x x"), None, false),
            (1, 0, text("x"), None, false),
        ],
    )?;
    let mut query = search("x", false);
    query.case_sensitive = false;
    let count = replace(&mut workbook, &query, "y", sheetrs_ops::SearchIn::Values)?;
    assert_eq!(count, 1);
    assert_eq!(cell(&workbook, 1, 0).ok_or("gone")?.value, text("y"));
    Ok(())
}

#[test]
fn replacing_a_whole_cell_leaves_the_cells_that_only_contain_the_text() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("x x"), None, false),
            (1, 0, text("x"), None, false),
        ],
    )?;
    let mut query = search("x", false);
    query.case_sensitive = false;
    replace(&mut workbook, &query, "y", sheetrs_ops::SearchIn::Values)?;
    assert_eq!(cell(&workbook, 0, 0).ok_or("gone")?.value, text("x x"));
    Ok(())
}

#[test]
fn replacing_reads_result_typed() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("abc"), None, false),
            (1, 0, Value::Number(12.0), None, false),
            (2, 0, text("x1"), None, false),
            (3, 0, text("1,5"), None, false),
            (4, 0, text("x1"), None, false),
        ],
    )?;
    let at_row = |workbook: &mut Workbook, row: u32, from: &str, to: &str| {
        let mut query = search(from, false);
        query.matching = sheetrs_ops::Matching::Contains;
        let scope = [cell_at("S1", row, 0)];
        replace_in(workbook, &scope, &query, to, sheetrs_ops::SearchIn::Values)
    };
    at_row(&mut workbook, 0, "abc", "123")?;
    assert_eq!(
        cell(&workbook, 0, 0).ok_or("gone")?.value,
        Value::Number(123.0)
    );
    at_row(&mut workbook, 1, "1", "x")?;
    assert_eq!(cell(&workbook, 1, 0).ok_or("gone")?.value, text("x2"));
    at_row(&mut workbook, 2, "x", "")?;
    assert_eq!(
        cell(&workbook, 2, 0).ok_or("gone")?.value,
        Value::Number(1.0)
    );
    at_row(&mut workbook, 3, "1,5", "")?;
    assert_eq!(cell(&workbook, 3, 0).ok_or("gone")?.value, Value::Empty);
    at_row(&mut workbook, 4, "x", "1,")?;
    assert_eq!(cell(&workbook, 4, 0).ok_or("gone")?.value, text("1,1"));
    Ok(())
}

fn workbook_with_two_formulas_of_texts() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("foobar"), Some("\"foo\"&\"bar\""), false),
            (1, 0, text("foobar"), Some("\"foo\"&\"bar\""), false),
        ],
    )?;
    Ok(workbook)
}

fn contains_foo() -> sheetrs_ops::Search {
    let mut query = search("foo", false);
    query.matching = sheetrs_ops::Matching::Contains;
    query
}

#[test]
fn replacing_in_the_values_of_a_formula_makes_it_a_value() -> TestResult {
    let mut workbook = workbook_with_two_formulas_of_texts()?;
    replace_in(
        &mut workbook,
        &[cell_at("S1", 1, 0)],
        &contains_foo(),
        "zap",
        sheetrs_ops::SearchIn::Values,
    )?;
    let second = cell(&workbook, 1, 0).ok_or("gone")?;
    assert_eq!(second.formula, None);
    assert_eq!(second.value, text("zapbar"));
    Ok(())
}

#[test]
fn replacing_in_the_formulas_keeps_a_formula_to_calculate_again() -> TestResult {
    let mut workbook = workbook_with_two_formulas_of_texts()?;
    replace_in(
        &mut workbook,
        &[cell_at("S1", 0, 0)],
        &contains_foo(),
        "zap",
        sheetrs_ops::SearchIn::Formulas,
    )?;
    let first = cell(&workbook, 0, 0).ok_or("gone")?;
    assert_eq!(
        first.formula,
        Some(Formula::Text("\"zap\"&\"bar\"".to_owned()))
    );
    assert!(first.stale);
    Ok(())
}

/// The office closes the parentheses of the text that a replacement leaves.
#[test]
fn a_replacement_that_leaves_a_parenthesis_open_keeps_the_formula_closed() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Number(1.0), Some("SUM(B1)+1"), false)],
    )?;
    replace_in(
        &mut workbook,
        &[cell_at("S1", 0, 0)],
        &sheetrs_ops::Search {
            text: ")".to_owned(),
            ..contains_foo()
        },
        "",
        sheetrs_ops::SearchIn::Formulas,
    )?;
    let replaced = cell(&workbook, 0, 0).ok_or("gone")?;
    assert_eq!(
        replaced.formula,
        Some(Formula::Text("SUM(B1+1)".to_owned()))
    );
    Ok(())
}

/// What no longer starts with `=` is typed as it is, not closed as a formula would be.
#[test]
fn a_replacement_that_ends_a_formula_is_typed_as_it_is() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Number(5.0), Some("5"), false)],
    )?;
    replace_in(
        &mut workbook,
        &[cell_at("S1", 0, 0)],
        &sheetrs_ops::Search {
            text: "=".to_owned(),
            ..contains_foo()
        },
        "(",
        sheetrs_ops::SearchIn::Formulas,
    )?;
    let replaced = cell(&workbook, 0, 0).ok_or("gone")?;
    assert_eq!(replaced.formula, None);
    assert_eq!(replaced.value, Value::Text("(5".into()));
    Ok(())
}

#[test]
fn a_cell_covered_twice_is_replaced_once() -> TestResult {
    let mut workbook = workbook_with_two_formulas_of_texts()?;
    let scope: Vec<sheetrs_ops::Reference> = vec![cell_at("S1", 0, 0), cell_at("S1", 0, 0)];
    let count = replace_in(
        &mut workbook,
        &scope,
        &contains_foo(),
        "zap",
        sheetrs_ops::SearchIn::Formulas,
    )?;
    assert_eq!(count, 1);
    Ok(())
}

#[test]
fn replacing_skips_array_formula_cells() -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.fill_array(
        CellPos { row: 0, col: 0 },
        CellPos { row: 1, col: 0 },
        "ROW(1:2)",
    )?;
    builder.finish();
    let mut query = search("1", false);
    query.matching = sheetrs_ops::Matching::Contains;
    assert_eq!(
        replace(&mut workbook, &query, "9", sheetrs_ops::SearchIn::Formulas)?,
        0
    );
    Ok(())
}

#[test]
fn replacing_in_a_missing_name_errors() {
    let mut workbook = Workbook::new();
    let name = sheetrs_ops::NameRef {
        name: "n".to_owned(),
        sheet: None,
    }
    .into();
    let result = replace_in(
        &mut workbook,
        &[name],
        &search("1", false),
        "9",
        sheetrs_ops::SearchIn::Values,
    );
    assert!(matches!(result, Err(Error::NoSuchName(_))));
}

#[test]
fn replacing_shared_formula_changes_the_cell_that_is_replaced() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    let mut query = search("A1", false);
    query.matching = sheetrs_ops::Matching::Contains;
    let count = replace_in(
        &mut workbook,
        &[cell_at("S2", 0, 1)],
        &query,
        "B1",
        sheetrs_ops::SearchIn::Formulas,
    )?;
    assert_eq!(count, 1);
    assert_eq!(
        formula_text(&workbook, "S2", 0, 1).as_deref(),
        Some("SUM(S1!B1:A5)")
    );
    Ok(())
}

#[test]
fn replacing_shared_formula_leaves_the_other_members_shared_formulas() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    let mut query = search("A1", false);
    query.matching = sheetrs_ops::Matching::Contains;
    replace_in(
        &mut workbook,
        &[cell_at("S2", 0, 1)],
        &query,
        "B1",
        sheetrs_ops::SearchIn::Formulas,
    )?;
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A20:A24)")
    );
    Ok(())
}

#[test]
fn replacing_values_turns_the_cell_that_is_replaced_into_a_value() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    let mut query = search("0", false);
    query.matching = sheetrs_ops::Matching::Whole;
    let count = replace_in(
        &mut workbook,
        &[cell_at("S2", 0, 1)],
        &query,
        "7",
        sheetrs_ops::SearchIn::Values,
    )?;
    assert_eq!(count, 1);
    let anchor = workbook
        .sheet("S2")
        .and_then(|view| view.get(CellPos { row: 0, col: 1 }))
        .ok_or("gone")?
        .to_cell();
    assert_eq!(anchor.formula, None);
    assert_eq!(anchor.value, Value::Number(7.0));
    Ok(())
}

#[test]
fn replacing_values_leaves_the_other_members_of_the_formula() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    let mut query = search("0", false);
    query.matching = sheetrs_ops::Matching::Whole;
    replace_in(
        &mut workbook,
        &[cell_at("S2", 0, 1)],
        &query,
        "7",
        sheetrs_ops::SearchIn::Values,
    )?;
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A20:A24)")
    );
    Ok(())
}

#[test]
fn a_replacement_over_a_missing_sheet_errors_and_changes_nothing() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, text("foo"), None, false)])?;
    let scope = [cell_at("S1", 0, 0), cell_at("Other", 0, 0)];
    let result = replace_in(
        &mut workbook,
        &scope,
        &search("foo", false),
        "bar",
        sheetrs_ops::SearchIn::Values,
    );
    assert!(matches!(result, Err(Error::NoSuchSheet(_))));
    assert_eq!(cell(&workbook, 0, 0).ok_or("gone")?.value, text("foo"));
    Ok(())
}

#[test]
fn a_formula_that_is_not_calculated_has_no_result_to_replace() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(1, 0, Value::Number(0.0), Some("1+2"), true)],
    )?;
    let mut query = search("0", false);
    query.matching = sheetrs_ops::Matching::Whole;
    let result = replace_in(
        &mut workbook,
        &[sheet_ref()],
        &query,
        "9",
        sheetrs_ops::SearchIn::Values,
    );
    assert!(matches!(result, Err(Error::NotCalculated)));
    Ok(())
}

fn workbook_with_two_prefixed_formulas() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    workbook.set_formula_grammar(sheetrs_core::FormulaGrammar::OpenFormula);
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(2.0), Some("of:=1+1"), false),
            (1, 0, Value::Number(2.0), Some("msoxl:=1+1"), false),
        ],
    )?;
    Ok(workbook)
}

#[test]
fn replacing_in_the_formulas_does_not_search_the_prefix() -> TestResult {
    let mut workbook = workbook_with_two_prefixed_formulas()?;
    let mut query = search("of", false);
    query.matching = sheetrs_ops::Matching::Contains;
    assert_eq!(
        replace(&mut workbook, &query, "x", sheetrs_ops::SearchIn::Formulas)?,
        0
    );
    Ok(())
}

#[test]
fn replacing_ods_formula_keeps_prefix() -> TestResult {
    let mut workbook = workbook_with_two_prefixed_formulas()?;
    let mut query = search("1", false);
    query.matching = sheetrs_ops::Matching::Contains;
    replace(&mut workbook, &query, "3", sheetrs_ops::SearchIn::Formulas)?;
    assert_eq!(
        formula_text(&workbook, "S1", 0, 0).as_deref(),
        Some("of:=3+3")
    );
    Ok(())
}

#[test]
fn a_formula_with_another_prefix_is_searched_and_written_as_it_is() -> TestResult {
    let mut workbook = workbook_with_two_prefixed_formulas()?;
    let mut query = search("1", false);
    query.matching = sheetrs_ops::Matching::Contains;
    replace(&mut workbook, &query, "3", sheetrs_ops::SearchIn::Formulas)?;
    assert_eq!(
        formula_text(&workbook, "S1", 1, 0).as_deref(),
        Some("msoxl:=3+3")
    );
    Ok(())
}

#[test]
fn letters_that_fold_to_several_are_found_once() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, text("Straße"), None, false)])?;
    let query = sheetrs_ops::Search {
        case_sensitive: false,
        matching: sheetrs_ops::Matching::Contains,
        ..search("s", false)
    };
    let found = sheetrs_ops::find(&workbook, &[sheet_ref()], &query)?;
    assert_eq!(positions(&found), [(0, 0)]);
    Ok(())
}

#[test]
fn letters_that_fold_to_several_are_replaced_once() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, text("Straße"), None, false)])?;
    let query = sheetrs_ops::Search {
        case_sensitive: false,
        matching: sheetrs_ops::Matching::Contains,
        ..search("s", false)
    };
    replace(&mut workbook, &query, "x", sheetrs_ops::SearchIn::Values)?;
    assert_eq!(cell(&workbook, 0, 0).ok_or("gone")?.value, text("xtraxe"));
    Ok(())
}

#[test]
fn a_wildcard_star_crosses_a_line_break() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, text("a\nc"), None, false)])?;
    let query = sheetrs_ops::Search {
        syntax: sheetrs_ops::Syntax::Wildcards,
        ..search("a*c", false)
    };
    replace(&mut workbook, &query, "Q", sheetrs_ops::SearchIn::Values)?;
    assert_eq!(cell(&workbook, 0, 0).ok_or("gone")?.value, text("Q"));
    Ok(())
}

#[test]
fn unconvertible_selection_changes_nothing() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Number(3.0), Some("1+2"), false)],
    )?;
    let name = sheetrs_ops::NameRef {
        name: "n".to_owned(),
        sheet: None,
    };
    let result = sheetrs_ops::apply(
        &mut workbook,
        &values_of(vec![from_references(vec![
            cell_at("S1", 0, 0),
            name.into(),
        ])]),
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    );
    assert!(matches!(result, Err(Error::NoSuchName(_))));
    assert!(cell(&workbook, 0, 0).ok_or("gone")?.formula.is_some());
    Ok(())
}

/// `A1` and `A2` hold formulas that are `1+2` and `2+2`, with a stale cache in the first and a cache of `0` in both.
fn workbook_with_a_stale_formula_and_one_that_is_not()
-> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(0.0), Some("1+2"), true),
            (1, 0, Value::Number(0.0), Some("2+2"), false),
        ],
    )?;
    Ok(workbook)
}

#[test]
fn calculate_calculates_the_stale_formulas() -> TestResult {
    let mut workbook = workbook_with_a_stale_formula_and_one_that_is_not()?;
    let now = sheetrs_calc::Clock::Fixed(45_000.0);
    apply(&mut workbook, &Operation::Calculate { now })?;
    assert_eq!(
        cell(&workbook, 0, 0).ok_or("gone")?.value,
        Value::Number(3.0)
    );
    Ok(())
}

#[test]
fn calculate_leaves_a_cache_that_is_not_stale() -> TestResult {
    let mut workbook = workbook_with_a_stale_formula_and_one_that_is_not()?;
    let now = sheetrs_calc::Clock::Fixed(45_000.0);
    apply(&mut workbook, &Operation::Calculate { now })?;
    assert_eq!(
        cell(&workbook, 1, 0).ok_or("gone")?.value,
        Value::Number(0.0)
    );
    Ok(())
}

#[test]
fn calculate_all_calculates_a_cache_that_is_not_stale() -> TestResult {
    let mut workbook = workbook_with_a_stale_formula_and_one_that_is_not()?;
    let now = sheetrs_calc::Clock::Fixed(45_000.0);
    apply(&mut workbook, &Operation::CalculateAll { now })?;
    assert_eq!(
        cell(&workbook, 1, 0).ok_or("gone")?.value,
        Value::Number(4.0)
    );
    Ok(())
}

#[test]
fn outside_sheet_rows_refused() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let hide = |runs: Vec<(u32, u32)>| ops::hide_rows("S1", lines(&runs));
    apply(&mut workbook, &hide(vec![(2, 1)]))?;
    assert!(matches!(
        apply(&mut workbook, &hide(vec![(5, 1), (1_048_575, 2)])),
        Err(Error::SpanBeyondSheet)
    ));
    Ok(())
}

#[test]
fn hiding_every_row_of_the_sheet_gives_one_run() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let hide = |runs: Vec<(u32, u32)>| ops::hide_rows("S1", lines(&runs));
    apply(&mut workbook, &hide(vec![(2, 1)]))?;
    apply(&mut workbook, &hide(vec![(0, 1_048_576)]))?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let runs: Vec<_> = view.row_attrs().map(|(a, b, _)| (a, b)).collect();
    assert_eq!(runs, [(0, 1_048_575)]);
    Ok(())
}

#[test]
fn showing_rows_keeps_visible_rows() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let hide = ops::hide_rows("S1", 0..3);
    apply(&mut workbook, &hide)?;
    let show = ops::show_rows("S1", 1..6);
    apply(&mut workbook, &show)?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let hidden: Vec<u32> = view
        .row_attrs()
        .filter(|(_, _, attrs)| attrs.visibility.is_hidden())
        .flat_map(|(first, last, _)| first..=last)
        .collect();
    assert_eq!(hidden, [0]);
    Ok(())
}

/// Column `C` of `S1` holds, over the numbers of `A1:A5`: `C1` a `SUBTOTAL` that leaves out the
/// hidden rows, `C2` one that does not, `C3` and `C4` an `AGGREGATE` that does and one that does
/// not, `C5` a `SUM`, `C6`, `C7` and `C8` formulas that read them, `C9` one that reads only
/// numbers and `C10` a `SUBTOTAL` whose code is a cell. The values they hold are the ones of a
/// calculation of every formula.
fn workbook_of_subtotals() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut cells: Vec<(u32, u32, Value, Option<&str>, bool)> = (0..5)
        .map(|row| (row, 0, Value::Number(f64::from(1_u32 << row)), None, false))
        .collect();
    for (row, text) in [
        "SUBTOTAL(109,A1:A5)",
        "SUBTOTAL(9,A1:A5)",
        "_xlfn.AGGREGATE(9,5,A1:A5)",
        "_xlfn.AGGREGATE(9,4,A1:A5)",
        "SUM(A1:A5)",
        "C1+1",
        "C6+1",
        "SUM(C1:C2)",
        "A1+1",
        "SUBTOTAL(A1,A1:A5)",
    ]
    .into_iter()
    .enumerate()
    {
        cells.push((
            u32::try_from(row)?,
            2,
            Value::Number(-1.0),
            Some(text),
            false,
        ));
    }
    put(&mut workbook, &cells)?;
    sheetrs_calc::recalculate(
        &mut workbook,
        sheetrs_calc::Options {
            now: sheetrs_calc::Clock::Fixed(45_000.0),
            all: true,
        },
    )?;
    Ok(workbook)
}

fn stale_in_column_c(workbook: &Workbook) -> Result<Vec<u32>, Box<dyn std::error::Error>> {
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    Ok((0..10)
        .filter(|row| {
            view.get(CellPos { row: *row, col: 2 })
                .is_some_and(|cell| cell.stale)
        })
        .collect())
}

fn values_of_column_c(workbook: &Workbook) -> Vec<Option<Value>> {
    (0..10)
        .map(|row| cell(workbook, row, 2).map(|cell| cell.value))
        .collect()
}

fn recalculated(workbook: &mut Workbook, all: bool) -> TestResult {
    sheetrs_calc::recalculate(
        workbook,
        sheetrs_calc::Options {
            now: sheetrs_calc::Clock::Fixed(45_000.0),
            all,
        },
    )?;
    Ok(())
}

#[test]
fn hiding_and_showing_rows_that_the_subtotals_do_not_read_marks_nothing() -> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    apply(&mut workbook, &ops::hide_rows("S1", 100..103))?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    apply(&mut workbook, &ops::show_rows("S1", 100..103))?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    Ok(())
}

#[test]
fn hiding_a_row_that_the_subtotals_read_marks_the_formulas_that_leave_out_hidden_rows_and_their_readers()
-> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    apply(&mut workbook, &ops::hide_rows("S1", 4..5))?;
    assert_eq!(stale_in_column_c(&workbook)?, [0, 2, 5, 6, 7, 9]);
    Ok(())
}

#[test]
fn hiding_rows_marks_the_subtotals_that_can_read_them() -> TestResult {
    let mut workbook = Workbook::new();
    let mut cells: Vec<(u32, u32, Value, Option<&str>, bool)> = (0..5)
        .map(|row| (row, 0, Value::Number(f64::from(1_u32 << row)), None, false))
        .collect();
    for (row, text) in [
        "SUBTOTAL(109,A:A)",
        "SUBTOTAL(109,A1:A5)",
        r#"SUBTOTAL(109,INDIRECT("A1:A5"))"#,
        "SUBTOTAL(109,OFFSET(A1,0,0,5,1))",
        "SUBTOTAL(109,A200:A205)",
    ]
    .into_iter()
    .enumerate()
    {
        cells.push((
            u32::try_from(row)?,
            2,
            Value::Number(-1.0),
            Some(text),
            false,
        ));
    }
    put(&mut workbook, &cells)?;
    recalculated(&mut workbook, true)?;
    // Row 101 is read by the whole column, and by the formulas whose reads are not in their text.
    apply(&mut workbook, &ops::hide_rows("S1", 100..101))?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let stale: Vec<u32> = (0..5)
        .filter(|row| {
            view.get(CellPos { row: *row, col: 2 })
                .is_some_and(|cell| cell.stale)
        })
        .collect();
    assert_eq!(stale, [0, 2, 3]);
    Ok(())
}

fn hide_or_show_rows(hide: bool, runs: &[(u32, u32)]) -> Operation {
    let (sheet, runs) = ("S1".to_owned(), runs.to_vec());
    if hide {
        ops::hide_rows(&sheet, lines(&runs))
    } else {
        ops::show_rows(&sheet, lines(&runs))
    }
}

/// Which cells of column `C` hold what `workbook_of_subtotals` gave them: those that leave out hidden rows are `C1`,
/// `C3` and `C10`, and the ones that read them are `C6`, `C7` and `C8`.
const MARKED_BY_HIDING_ROWS: [u32; 6] = [0, 2, 5, 6, 7, 9];

#[test]
fn hiding_rows_marks_the_formulas_that_leave_out_hidden_rows_and_their_readers() -> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    apply(&mut workbook, &hide_or_show_rows(true, &[(1, 2)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, MARKED_BY_HIDING_ROWS);
    Ok(())
}

#[test]
fn a_calculation_of_the_stale_formulas_after_hiding_rows_gives_what_a_calculation_of_all_gives()
-> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(1, 2)]))?;
    let mut all = workbook.clone();
    recalculated(&mut workbook, false)?;
    recalculated(&mut all, true)?;
    assert_eq!(values_of_column_c(&workbook), values_of_column_c(&all));
    Ok(())
}

#[test]
fn hiding_rows_leaves_out_their_values_in_the_subtotals() -> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(1, 2)]))?;
    recalculated(&mut workbook, false)?;
    assert_eq!(
        cell(&workbook, 0, 2).map(|cell| cell.value),
        Some(Value::Number(1.0 + 8.0 + 16.0))
    );
    assert_eq!(
        cell(&workbook, 5, 2).map(|cell| cell.value),
        Some(Value::Number(26.0))
    );
    Ok(())
}

#[test]
fn hiding_rows_that_are_hidden_or_showing_rows_that_are_not_marks_nothing() -> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(1, 2)]))?;
    recalculated(&mut workbook, false)?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(1, 2)]))?;
    apply(&mut workbook, &hide_or_show_rows(false, &[(8, 3)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    Ok(())
}

#[test]
fn showing_a_hidden_row_marks_the_formulas_that_leave_out_hidden_rows_and_their_readers()
-> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(1, 2)]))?;
    recalculated(&mut workbook, false)?;
    apply(&mut workbook, &hide_or_show_rows(false, &[(2, 1)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, MARKED_BY_HIDING_ROWS);
    Ok(())
}

#[test]
fn a_calculation_of_the_stale_formulas_after_showing_a_row_gives_what_a_calculation_of_all_gives()
-> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(1, 2)]))?;
    recalculated(&mut workbook, false)?;
    apply(&mut workbook, &hide_or_show_rows(false, &[(2, 1)]))?;
    let mut all = workbook.clone();
    recalculated(&mut workbook, false)?;
    recalculated(&mut all, true)?;
    assert_eq!(values_of_column_c(&workbook), values_of_column_c(&all));
    Ok(())
}

#[test]
fn hiding_rows_marks_nothing_in_a_sheet_without_formulas_that_leave_them_out() -> TestResult {
    let mut plain = Workbook::new();
    put(
        &mut plain,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 2, Value::Number(1.0), Some("SUM(A1:A5)"), false),
            (1, 2, Value::Number(1.0), Some("SUBTOTAL(9,A1:A5)"), false),
        ],
    )?;
    apply(&mut plain, &hide_or_show_rows(true, &[(1, 2)]))?;
    assert_eq!(stale_in_column_c(&plain)?, Vec::<u32>::new());
    Ok(())
}

/// The attributes of a row that a filter hides.
fn filtered_line() -> LineAttrs {
    LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    }
}

/// The subtotal workbook with its rows 2 and 3 filtered, and calculated.
fn workbook_of_subtotals_with_filtered_rows() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = workbook_of_subtotals()?;
    workbook.replace_row_attrs(0, 1, 2, &filtered_line())?;
    recalculated(&mut workbook, true)?;
    Ok(workbook)
}

#[test]
fn hiding_a_filtered_row_by_hand_marks_nothing() -> TestResult {
    let mut workbook = workbook_of_subtotals_with_filtered_rows()?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    apply(&mut workbook, &hide_or_show_rows(true, &[(1, 1)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    Ok(())
}

#[test]
fn hiding_a_filtered_row_by_hand_leaves_it_filtered() -> TestResult {
    let mut workbook = workbook_of_subtotals_with_filtered_rows()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(1, 1)]))?;
    assert_eq!(row_visibility(&workbook, 1), Some(LineVisibility::Filtered));
    Ok(())
}

#[test]
fn hiding_a_shown_row_by_hand_marks_the_formulas_that_leave_out_hidden_rows_and_not_the_filtered_subtotal()
-> TestResult {
    let mut workbook = workbook_of_subtotals_with_filtered_rows()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(4, 1)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, MARKED_BY_HIDING_ROWS);
    Ok(())
}

#[test]
fn showing_a_filtered_row_shows_it() -> TestResult {
    let mut workbook = workbook_of_subtotals_with_filtered_rows()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(4, 1)]))?;
    recalculated(&mut workbook, false)?;
    apply(&mut workbook, &hide_or_show_rows(false, &[(1, 1)]))?;
    assert_eq!(row_visibility(&workbook, 1), None);
    Ok(())
}

#[test]
fn showing_a_filtered_row_marks_every_formula_that_leaves_out_filtered_rows() -> TestResult {
    let mut workbook = workbook_of_subtotals_with_filtered_rows()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(4, 1)]))?;
    recalculated(&mut workbook, false)?;
    apply(&mut workbook, &hide_or_show_rows(false, &[(1, 1)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, [0, 1, 2, 5, 6, 7, 9]);
    Ok(())
}

#[test]
fn a_calculation_of_the_stale_formulas_after_showing_a_filtered_row_gives_what_a_calculation_of_all_gives()
-> TestResult {
    let mut workbook = workbook_of_subtotals_with_filtered_rows()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(4, 1)]))?;
    recalculated(&mut workbook, false)?;
    apply(&mut workbook, &hide_or_show_rows(false, &[(1, 1)]))?;
    let mut all = workbook.clone();
    recalculated(&mut workbook, false)?;
    recalculated(&mut all, true)?;
    assert_eq!(values_of_column_c(&workbook), values_of_column_c(&all));
    Ok(())
}

#[test]
fn showing_a_row_hidden_by_hand_marks_the_formulas_that_leave_out_hidden_rows() -> TestResult {
    let mut workbook = workbook_of_subtotals_with_filtered_rows()?;
    apply(&mut workbook, &hide_or_show_rows(true, &[(4, 1)]))?;
    recalculated(&mut workbook, false)?;
    apply(&mut workbook, &hide_or_show_rows(false, &[(4, 1)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, MARKED_BY_HIDING_ROWS);
    Ok(())
}

fn row_visibility(workbook: &Workbook, row: u32) -> Option<LineVisibility> {
    workbook
        .sheet("S1")
        .and_then(|view| view.row_attrs_at(row).map(|attrs| attrs.visibility))
}

#[test]
fn hiding_marks_other_sheet_hidden_aware_formula() -> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    let mut builder = workbook.sheet_builder("S2");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(-1.0),
            formula: Some(Formula::Text("SUBTOTAL(109,S1!A1:A5)".to_owned())),
            stale: false,
        },
    )?;
    builder.finish();
    apply(&mut workbook, &ops::hide_rows("S1", 0..1))?;
    let stale = workbook
        .sheet("S2")
        .and_then(|view| view.get(CellPos { row: 0, col: 0 }))
        .map(|cell| cell.stale);
    assert_eq!(stale, Some(true));
    Ok(())
}

fn sheet_names(workbook: &Workbook) -> Vec<String> {
    workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect()
}

fn workbook_of_three() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    for name in ["A", "B", "C"] {
        let mut builder = workbook.sheet_builder(name);
        builder.set(
            CellPos { row: 0, col: 0 },
            &Cell {
                value: Value::Number(1.0),
                formula: None,
                stale: false,
            },
        )?;
        builder.finish();
    }
    Ok(workbook)
}

fn add_sheet(name: &str, position: usize) -> Operation {
    Operation::AddSheet {
        name: name.to_owned(),
        position,
    }
}

#[test]
fn sheets_are_added_at_a_position_and_at_the_end() -> TestResult {
    let mut workbook = workbook_of_three()?;
    workbook.define_name(sheetrs_core::NamedExpression {
        name: "n".to_owned(),
        scope: Some(1),
        expression: "B!$A$1".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    apply(&mut workbook, &add_sheet("X", 1))?;
    apply(&mut workbook, &add_sheet("Y", 99))?;
    assert_eq!(sheet_names(&workbook), ["A", "X", "B", "C", "Y"]);
    Ok(())
}

#[test]
fn names_follow_a_sheet_added_at_a_position() -> TestResult {
    let mut workbook = workbook_of_three()?;
    workbook.define_name(sheetrs_core::NamedExpression {
        name: "n".to_owned(),
        scope: Some(1),
        expression: "B!$A$1".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    apply(&mut workbook, &add_sheet("X", 1))?;
    apply(&mut workbook, &add_sheet("Y", 99))?;
    assert_eq!(workbook.names()[0].scope, Some(2), "the name stays with B");
    Ok(())
}

#[test]
fn a_sheet_name_that_exists_is_refused_whatever_its_case() -> TestResult {
    let mut workbook = workbook_of_three()?;
    apply(&mut workbook, &add_sheet("X", 1))?;
    let result = apply(&mut workbook, &add_sheet("x", 0));
    assert!(matches!(result, Err(Error::SheetExists(_))));
    Ok(())
}

#[test]
fn a_sheet_name_with_a_character_the_office_refuses_is_invalid() -> TestResult {
    let mut workbook = workbook_of_three()?;
    for name in ["", "a/b", "'q", "q'", "a]b"] {
        let result = apply(&mut workbook, &add_sheet(name, 0));
        assert!(
            matches!(result, Err(Error::InvalidSheetName { .. })),
            "{name:?}"
        );
    }
    Ok(())
}

#[test]
fn a_sheet_name_may_have_an_apostrophe_inside() -> TestResult {
    let mut workbook = workbook_of_three()?;
    apply(&mut workbook, &add_sheet("it's", 0))?;
    assert_eq!(sheet_names(&workbook).len(), 4);
    Ok(())
}

fn workbook_of_three_with_a_name_in_each() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = workbook_of_three()?;
    for scope in [0, 1, 2] {
        workbook.define_name(sheetrs_core::NamedExpression {
            name: format!("n{scope}"),
            scope: Some(scope),
            expression: "A!$A$1".to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }
    Ok(workbook)
}

fn move_sheet_to(sheet: &str, position: usize) -> Operation {
    Operation::MoveSheet {
        sheet: sheet.to_owned(),
        position,
    }
}

#[test]
fn a_sheet_moves_to_the_end() -> TestResult {
    let mut workbook = workbook_of_three_with_a_name_in_each()?;
    apply(&mut workbook, &move_sheet_to("A", 99))?;
    assert_eq!(sheet_names(&workbook), ["B", "C", "A"]);
    Ok(())
}

#[test]
fn names_follow_a_sheet_that_moves_to_the_end() -> TestResult {
    let mut workbook = workbook_of_three_with_a_name_in_each()?;
    apply(&mut workbook, &move_sheet_to("A", 99))?;
    let scopes: Vec<_> = workbook.names().iter().map(|name| name.scope).collect();
    assert_eq!(scopes, [Some(2), Some(0), Some(1)]);
    Ok(())
}

#[test]
fn a_sheet_moves_back_to_the_start() -> TestResult {
    let mut workbook = workbook_of_three_with_a_name_in_each()?;
    apply(&mut workbook, &move_sheet_to("A", 99))?;
    apply(&mut workbook, &move_sheet_to("A", 0))?;
    assert_eq!(sheet_names(&workbook), ["A", "B", "C"]);
    Ok(())
}

#[test]
fn names_follow_a_sheet_that_moves_back_to_the_start() -> TestResult {
    let mut workbook = workbook_of_three_with_a_name_in_each()?;
    apply(&mut workbook, &move_sheet_to("A", 99))?;
    apply(&mut workbook, &move_sheet_to("A", 0))?;
    let scopes: Vec<_> = workbook.names().iter().map(|name| name.scope).collect();
    assert_eq!(scopes, [Some(0), Some(1), Some(2)]);
    Ok(())
}

#[test]
fn moving_a_missing_sheet_is_reported() -> TestResult {
    let mut workbook = workbook_of_three()?;
    assert!(matches!(
        apply(&mut workbook, &move_sheet_to("Missing", 0)),
        Err(Error::NoSuchSheet(_))
    ));
    Ok(())
}

#[test]
fn hiding_every_sheet_keeps_the_last_shown() -> TestResult {
    let mut workbook = workbook_of_three()?;
    for name in ["A", "B", "C"] {
        apply(&mut workbook, &Operation::hide_sheet(name))?;
    }
    let shown: Vec<bool> = workbook
        .sheets()
        .map(|view| view.visibility() == sheetrs_core::Visibility::Visible)
        .collect();
    assert_eq!(shown, [false, false, true]);
    Ok(())
}

#[test]
fn a_hidden_sheet_is_shown() -> TestResult {
    let mut workbook = workbook_of_three()?;
    apply(&mut workbook, &Operation::hide_sheet("A"))?;
    apply(&mut workbook, &Operation::show_sheet("A"))?;
    assert_eq!(
        workbook.sheet("A").ok_or("no sheet")?.visibility(),
        sheetrs_core::Visibility::Visible
    );
    Ok(())
}

/// A workbook of three sheets, with `A` moved to the end, `X` added at the second place and `B` hidden, as it reads
/// after being written in XLSX.
fn workbook_of_moved_added_and_hidden_sheets_written_and_read()
-> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = workbook_of_three()?;
    apply(&mut workbook, &move_sheet_to("A", 2))?;
    apply(&mut workbook, &add_sheet("X", 1))?;
    apply(&mut workbook, &Operation::hide_sheet("B"))?;
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    bytes.set_position(0);
    Ok(sheetrs_xlsx::read(bytes)?)
}

#[test]
fn the_order_of_sheets_survives_writing_xlsx() -> TestResult {
    let read = workbook_of_moved_added_and_hidden_sheets_written_and_read()?;
    assert_eq!(sheet_names(&read), ["B", "X", "C", "A"]);
    Ok(())
}

#[test]
fn the_visibility_of_sheets_survives_writing_xlsx() -> TestResult {
    let read = workbook_of_moved_added_and_hidden_sheets_written_and_read()?;
    let shown: Vec<bool> = read
        .sheets()
        .map(|view| view.visibility() == sheetrs_core::Visibility::Visible)
        .collect();
    assert_eq!(shown, [false, true, true, true]);
    Ok(())
}

#[test]
fn plan_recalculates_after_staling_operation() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Number(0.0), Some("1+2"), true)],
    )?;
    let to_values = || ops::to_values("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 });
    sheetrs_ops::execute(
        &mut workbook,
        &[
            to_values(),
            Operation::AddSheet {
                name: "S2".to_owned(),
                position: 1,
            },
            to_values(),
        ],
        sheetrs_calc::Clock::Fixed(45_000.0),
        &sheetrs_ops::Clipboard::new(),
    )?;
    assert_eq!(
        cell(&workbook, 0, 0).ok_or("gone")?.value,
        Value::Number(3.0)
    );
    Ok(())
}

fn add_rows(first: u32, count: u32) -> Operation {
    ops::insert_rows("S1", first..first + count)
}

fn add_columns(first: u32, count: u32) -> Operation {
    ops::insert_columns("S1", first..first + count)
}

fn formula_in(workbook: &Workbook, row: u32, col: u32) -> Option<String> {
    formula_text(workbook, "S1", row, col)
}

/// `A1:A3` with numbers and, in column `B`, formulas that read them in the ways a row insertion treats differently,
/// with two rows inserted before the third.
fn workbook_with_two_rows_inserted() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1, 0, Value::Number(2.0), None, false),
            (2, 0, Value::Number(3.0), None, false),
            (0, 1, Value::Number(6.0), Some("SUM(A1:A3)"), false),
            (1, 1, Value::Number(3.0), Some("A3"), false),
            (2, 1, Value::Number(3.0), Some("$A$3"), false),
            (3, 1, Value::Number(6.0), Some("SUM(A:A)"), false),
            (4, 1, Value::Number(3.0), Some("SUM(3:3)"), false),
            (5, 1, Value::Number(1.0), Some("SUM(A1:A2)"), false),
        ],
    )?;
    apply(&mut workbook, &add_rows(2, 2))?;
    Ok(workbook)
}

#[test]
fn inserting_rows_moves_the_cells_below() -> TestResult {
    let workbook = workbook_with_two_rows_inserted()?;
    assert_eq!(
        cell(&workbook, 1, 0).ok_or("no cell")?.value,
        Value::Number(2.0)
    );
    assert!(cell(&workbook, 2, 0).is_none());
    assert!(cell(&workbook, 3, 0).is_none());
    assert_eq!(
        cell(&workbook, 4, 0).ok_or("no cell")?.value,
        Value::Number(3.0)
    );
    assert!(cell(&workbook, 2, 1).is_none());
    Ok(())
}

#[test]
fn inserting_rows_inside_a_range_grows_it() -> TestResult {
    let workbook = workbook_with_two_rows_inserted()?;
    assert_eq!(formula_in(&workbook, 0, 1).as_deref(), Some("SUM(A1:A5)"));
    Ok(())
}

#[test]
fn inserting_rows_moves_the_references_to_cells_and_rows_below() -> TestResult {
    let workbook = workbook_with_two_rows_inserted()?;
    assert_eq!(formula_in(&workbook, 1, 1).as_deref(), Some("A5"));
    assert_eq!(formula_in(&workbook, 4, 1).as_deref(), Some("$A$5"));
    assert_eq!(formula_in(&workbook, 6, 1).as_deref(), Some("SUM(5:5)"));
    Ok(())
}

#[test]
fn inserting_rows_leaves_the_references_that_they_do_not_reach() -> TestResult {
    let workbook = workbook_with_two_rows_inserted()?;
    assert_eq!(formula_in(&workbook, 5, 1).as_deref(), Some("SUM(A:A)"));
    assert_eq!(formula_in(&workbook, 7, 1).as_deref(), Some("SUM(A1:A2)"));
    Ok(())
}

/// `A1:C1` with numbers and formulas under them, with a column inserted before the second.
fn workbook_with_a_column_inserted() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(2.0), None, false),
            (0, 2, Value::Number(3.0), None, false),
            (1, 0, Value::Number(6.0), Some("SUM(A1:C1)"), false),
            (1, 1, Value::Number(2.0), Some("B1"), false),
            (1, 2, Value::Number(6.0), Some("SUM(A:C)"), false),
            (1, 3, Value::Number(0.0), Some("SUM(A1:A1)+SUM(1:1)"), false),
        ],
    )?;
    apply(&mut workbook, &add_columns(1, 1))?;
    Ok(workbook)
}

#[test]
fn inserting_columns_moves_the_cells_after() -> TestResult {
    let workbook = workbook_with_a_column_inserted()?;
    assert_eq!(
        cell(&workbook, 0, 0).ok_or("no cell")?.value,
        Value::Number(1.0)
    );
    assert!(cell(&workbook, 0, 1).is_none());
    assert_eq!(
        cell(&workbook, 0, 2).ok_or("no cell")?.value,
        Value::Number(2.0)
    );
    assert_eq!(
        cell(&workbook, 0, 3).ok_or("no cell")?.value,
        Value::Number(3.0)
    );
    Ok(())
}

#[test]
fn inserting_columns_inside_a_range_grows_it() -> TestResult {
    let workbook = workbook_with_a_column_inserted()?;
    assert_eq!(formula_in(&workbook, 1, 0).as_deref(), Some("SUM(A1:D1)"));
    assert_eq!(formula_in(&workbook, 1, 3).as_deref(), Some("SUM(A:D)"));
    Ok(())
}

#[test]
fn inserting_columns_moves_the_reference_to_a_cell_after() -> TestResult {
    let workbook = workbook_with_a_column_inserted()?;
    assert_eq!(formula_in(&workbook, 1, 2).as_deref(), Some("C1"));
    Ok(())
}

#[test]
fn inserting_columns_leaves_the_references_that_they_do_not_reach() -> TestResult {
    let workbook = workbook_with_a_column_inserted()?;
    assert_eq!(
        formula_in(&workbook, 1, 4).as_deref(),
        Some("SUM(A1:A1)+SUM(1:1)")
    );
    Ok(())
}

#[test]
fn insertion_after_range_keeps_size() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1, 0, Value::Number(2.0), None, false),
            (0, 1, Value::Number(3.0), Some("SUM(A1:A2)"), false),
        ],
    )?;
    apply(&mut workbook, &add_rows(2, 1))?;
    assert_eq!(formula_in(&workbook, 0, 1).as_deref(), Some("SUM(A1:A2)"));
    Ok(())
}

#[test]
fn an_unrelated_local_range_keeps_its_text() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let mut builder = workbook.sheet_builder("S2");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(0.0),
            formula: Some(Formula::Text("SUM(B1:B5)".to_owned())),
            stale: false,
        },
    )?;
    builder.finish();
    apply(&mut workbook, &add_rows(2, 1))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("SUM(B1:B5)")
    );
    Ok(())
}

#[test]
fn an_unrelated_local_range_is_not_recalculated() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let mut builder = workbook.sheet_builder("S2");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(0.0),
            formula: Some(Formula::Text("SUM(B1:B5)".to_owned())),
            stale: false,
        },
    )?;
    builder.finish();
    apply(&mut workbook, &add_rows(2, 1))?;
    assert!(
        workbook
            .sheet("S2")
            .and_then(|view| view.get(CellPos { row: 0, col: 0 }))
            .is_some_and(|view| !view.to_cell().stale),
        "a formula that does not read the sheet keeps its result"
    );
    Ok(())
}

/// `S2` holds formulas that read `S1` in `A1:A4`, and a name of the workbook reads `S1!A2:A4`; one row is inserted in
/// `S1` before its third.
fn workbook_with_a_row_inserted_in_a_sheet_that_others_read()
-> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let mut builder = workbook.sheet_builder("S2");
    for (row, text) in [
        (0, "SUM(S1!A1:A5)"),
        (1, "S1!A3"),
        (2, "SUM(S1!A:A)"),
        (3, "A3"),
    ] {
        builder.set(
            CellPos { row, col: 0 },
            &Cell {
                value: Value::Number(0.0),
                formula: Some(Formula::Text(text.to_owned())),
                stale: false,
            },
        )?;
    }
    builder.finish();
    workbook.define_name(sheetrs_core::NamedExpression {
        name: "NN".to_owned(),
        scope: None,
        expression: "S1!$A$2:$A$4".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    apply(&mut workbook, &add_rows(2, 1))?;
    Ok(workbook)
}

#[test]
fn an_insertion_rewrites_the_references_to_its_sheet_from_other_sheets() -> TestResult {
    let workbook = workbook_with_a_row_inserted_in_a_sheet_that_others_read()?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("SUM('S1'!A1:A6)")
    );
    assert_eq!(
        formula_text(&workbook, "S2", 1, 0).as_deref(),
        Some("'S1'!A4")
    );
    Ok(())
}

#[test]
fn an_insertion_leaves_a_whole_column_of_its_sheet_and_the_references_to_another() -> TestResult {
    let workbook = workbook_with_a_row_inserted_in_a_sheet_that_others_read()?;
    assert_eq!(
        formula_text(&workbook, "S2", 2, 0).as_deref(),
        Some("SUM(S1!A:A)")
    );
    assert_eq!(formula_text(&workbook, "S2", 3, 0).as_deref(), Some("A3"));
    Ok(())
}

#[test]
fn an_insertion_calculates_again_a_formula_that_reads_a_whole_line_of_its_sheet() -> TestResult {
    let workbook = workbook_with_a_row_inserted_in_a_sheet_that_others_read()?;
    assert!(
        workbook
            .sheet("S2")
            .and_then(|view| view.get(CellPos { row: 2, col: 0 }))
            .is_some_and(|view| view.to_cell().stale)
    );
    Ok(())
}

#[test]
fn an_insertion_rewrites_the_names_that_read_its_sheet() -> TestResult {
    let workbook = workbook_with_a_row_inserted_in_a_sheet_that_others_read()?;
    assert_eq!(workbook.names().len(), 1);
    assert_eq!(workbook.names()[0].expression, "'S1'!$A$2:$A$5");
    Ok(())
}

#[test]
fn insertion_flags_growing_ranges_only() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(1.0), Some("SUM(A1:A2)"), false),
            (1, 1, Value::Number(1.0), Some("A1"), false),
        ],
    )?;
    apply(&mut workbook, &add_rows(1, 1))?;
    // The range that the new row grows is calculated again; the reference that only moves keeps
    // its result.
    assert!(cell(&workbook, 0, 1).ok_or("no cell")?.stale);
    assert!(!cell(&workbook, 2, 1).ok_or("no cell")?.stale);
    Ok(())
}

/// Numbers in `A1`, in the last row and in the last column, and the formula `A1` in `B2`.
fn workbook_with_cells_at_the_edges() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1_048_575, 0, Value::Number(2.0), None, false),
            (0, 16_383, Value::Number(3.0), None, false),
            (1, 1, Value::Number(1.0), Some("A1"), false),
        ],
    )?;
    Ok(workbook)
}

#[test]
fn an_insertion_of_no_lines_is_refused() -> TestResult {
    let mut workbook = workbook_with_cells_at_the_edges()?;
    for operation in [add_rows(1, 0), add_columns(0, 0)] {
        let result = apply(&mut workbook, &operation);
        assert!(matches!(result, Err(Error::EmptyInsertion)), "{result:?}");
    }
    Ok(())
}

#[test]
fn an_insertion_that_pushes_a_cell_out_of_the_sheet_is_refused() -> TestResult {
    let mut workbook = workbook_with_cells_at_the_edges()?;
    for operation in [add_rows(1, 1), add_columns(1, 1)] {
        let result = apply(&mut workbook, &operation);
        assert!(
            matches!(result, Err(Error::InsertionPushesCellsOut)),
            "{result:?}"
        );
    }
    Ok(())
}

#[test]
fn an_insertion_past_the_edge_of_the_sheet_is_refused() -> TestResult {
    let mut workbook = workbook_with_cells_at_the_edges()?;
    for operation in [
        add_rows(1_048_576, 1),
        Operation::Insert {
            target: RowsRef {
                sheet: "S1".to_owned(),
                first: u32::MAX,
                count: 2,
            }
            .into(),
        },
        add_columns(16_384, 1),
    ] {
        let result = apply(&mut workbook, &operation);
        assert!(matches!(result, Err(Error::SpanBeyondSheet)), "{result:?}");
    }
    Ok(())
}

#[test]
fn a_refused_insertion_changes_nothing() -> TestResult {
    let mut workbook = workbook_with_cells_at_the_edges()?;
    let before = workbook.fingerprint();
    for operation in [add_rows(1, 1), add_rows(1_048_576, 1), add_columns(1, 1)] {
        let _ = apply(&mut workbook, &operation);
    }
    assert_eq!(workbook.fingerprint(), before);
    assert!(cell(&workbook, 2, 0).is_none());
    assert_eq!(formula_in(&workbook, 1, 1).as_deref(), Some("A1"));
    Ok(())
}

#[test]
fn an_insertion_at_the_last_row_keeps_the_rest_when_nothing_is_in_it() -> TestResult {
    let mut other = Workbook::new();
    put(
        &mut other,
        &[(1_048_574, 0, Value::Number(2.0), None, false)],
    )?;
    apply(&mut other, &add_rows(1_048_575, 1))?;
    assert_eq!(
        cell(&other, 1_048_574, 0).ok_or("no cell")?.value,
        Value::Number(2.0)
    );
    Ok(())
}

fn array_rows(workbook: &Workbook) -> Result<Vec<(u32, u32)>, Box<dyn std::error::Error>> {
    Ok(workbook
        .sheet("S1")
        .ok_or("no sheet")?
        .array_areas()
        .iter()
        .map(|(a, b)| (a.row, b.row))
        .collect())
}

#[test]
fn an_insertion_between_two_arrays_moves_the_second() -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.fill_array(
        CellPos { row: 0, col: 0 },
        CellPos { row: 2, col: 0 },
        "ROW(1:3)",
    )?;
    builder.fill_array(
        CellPos { row: 5, col: 0 },
        CellPos { row: 6, col: 0 },
        "ROW(1:2)",
    )?;
    builder.finish();
    apply(&mut workbook, &add_rows(3, 1))?;
    assert_eq!(array_rows(&workbook)?, vec![(0, 2), (6, 7)]);
    Ok(())
}

#[test]
fn insertion_writes_out_shared_formulas() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    apply(&mut workbook, &add_rows(2, 2))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 1).as_deref(),
        Some("SUM('S1'!A1:A7)")
    );
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A22:A26)")
    );
    Ok(())
}

/// Rows `1` to `3` with a number each: the second 30 points high with the style 5, the third hidden with the style 6,
/// and a row inserted before the third.
fn workbook_with_a_row_inserted_between_attributes() -> Result<Workbook, Box<dyn std::error::Error>>
{
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    for row in 0..4 {
        builder.set(
            CellPos { row, col: 0 },
            &Cell {
                value: Value::Number(f64::from(row)),
                formula: None,
                stale: false,
            },
        )?;
    }
    builder.set_row_attrs(1, &line(false, Some(30.0)));
    builder.set_row_attrs(2, &line(true, None));
    builder.set_cell_style(CellPos { row: 1, col: 0 }, 5);
    builder.set_cell_style(CellPos { row: 2, col: 0 }, 6);
    builder.finish();
    apply(&mut workbook, &add_rows(2, 1))?;
    Ok(workbook)
}

#[test]
fn an_inserted_row_takes_the_attributes_of_the_row_above() -> TestResult {
    let workbook = workbook_with_a_row_inserted_between_attributes()?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let rows: Vec<_> = view
        .row_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.clone()))
        .collect();
    assert_eq!(
        rows,
        vec![
            (1, 1, line(false, Some(30.0))),
            (2, 2, line(true, Some(30.0))),
            (3, 3, line(true, None)),
        ]
    );
    Ok(())
}

#[test]
fn an_inserted_row_takes_the_cell_styles_of_the_row_above() -> TestResult {
    let workbook = workbook_with_a_row_inserted_between_attributes()?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let styles: Vec<_> = view
        .styled_cells()
        .map(|(pos, style)| (pos.row, style))
        .collect();
    assert_eq!(styles, vec![(1, 5), (2, 5), (3, 6)]);
    Ok(())
}

#[test]
fn insertion_missing_sheet_reported() {
    let mut workbook = Workbook::new();
    let result = apply(&mut workbook, &ops::insert_columns("Missing", 0..1));
    assert!(matches!(result, Err(Error::NoSuchSheet(name)) if name == "Missing"));
}

/// `A1` with a number, the style 5 and a row of 30 points, and two rows inserted before the first.
fn workbook_with_rows_inserted_before_the_first() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        },
    )?;
    builder.set_row_attrs(0, &line(false, Some(30.0)));
    builder.set_cell_style(CellPos { row: 0, col: 0 }, 5);
    builder.finish();
    apply(&mut workbook, &add_rows(0, 2))?;
    Ok(workbook)
}

#[test]
fn rows_inserted_before_the_first_take_no_row_attributes() -> TestResult {
    let workbook = workbook_with_rows_inserted_before_the_first()?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let rows: Vec<_> = view
        .row_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.clone()))
        .collect();
    assert_eq!(rows, vec![(2, 2, line(false, Some(30.0)))]);
    Ok(())
}

#[test]
fn rows_inserted_before_the_first_take_no_cell_style() -> TestResult {
    let workbook = workbook_with_rows_inserted_before_the_first()?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let styles: Vec<_> = view
        .styled_cells()
        .map(|(pos, style)| (pos.row, style))
        .collect();
    assert_eq!(styles, vec![(2, 5)]);
    Ok(())
}

#[test]
fn rows_inserted_before_the_first_move_its_cell() -> TestResult {
    let workbook = workbook_with_rows_inserted_before_the_first()?;
    assert_eq!(
        cell(&workbook, 2, 0).ok_or("no cell")?.value,
        Value::Number(1.0)
    );
    Ok(())
}

/// Numbers in `A1:C1`, styles 4, 5 and 6 on them and the style 5 on `B3`, and two columns inserted before the third.
fn workbook_with_columns_inserted_between_styles() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    for col in 0..3 {
        builder.set(
            CellPos { row: 0, col },
            &Cell {
                value: Value::Number(f64::from(col)),
                formula: None,
                stale: false,
            },
        )?;
    }
    builder.set_cell_style(CellPos { row: 0, col: 0 }, 4);
    builder.set_cell_style(CellPos { row: 0, col: 1 }, 5);
    builder.set_cell_style(CellPos { row: 2, col: 1 }, 5);
    builder.set_cell_style(CellPos { row: 0, col: 2 }, 6);
    builder.finish();
    apply(&mut workbook, &add_columns(2, 2))?;
    Ok(workbook)
}

#[test]
fn inserted_columns_take_left_style() -> TestResult {
    let workbook = workbook_with_columns_inserted_between_styles()?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let mut styles: Vec<_> = view
        .styled_cells()
        .map(|(pos, style)| (pos.row, pos.col, style))
        .collect();
    styles.sort_unstable();
    assert_eq!(
        styles,
        vec![
            (0, 0, 4),
            (0, 1, 5),
            (0, 2, 5),
            (0, 3, 5),
            (0, 4, 6),
            (2, 1, 5),
            (2, 2, 5),
            (2, 3, 5)
        ]
    );
    Ok(())
}

#[test]
fn inserted_columns_move_the_cells_after() -> TestResult {
    let workbook = workbook_with_columns_inserted_between_styles()?;
    assert_eq!(
        cell(&workbook, 0, 4).ok_or("no cell")?.value,
        Value::Number(2.0)
    );
    Ok(())
}

#[test]
fn inserted_columns_leave_no_cell() -> TestResult {
    let workbook = workbook_with_columns_inserted_between_styles()?;
    assert!(cell(&workbook, 0, 2).is_none());
    Ok(())
}

/// A sheet with a number in `A1`, a hidden last row and last column, and styles beyond `A1` in the last row and the
/// last column.
fn workbook_with_attributes_at_the_edges() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        },
    )?;
    builder.set_row_attrs(1_048_575, &line(true, None));
    builder.set_column_attrs(16_383, 16_383, &line(true, Some(20.0)));
    builder.set_cell_style(
        CellPos {
            row: 1_048_575,
            col: 2,
        },
        3,
    );
    builder.set_cell_style(
        CellPos {
            row: 4,
            col: 16_383,
        },
        3,
    );
    builder.finish();
    Ok(workbook)
}

#[test]
fn the_attributes_of_a_row_pushed_off_the_sheet_are_dropped() -> TestResult {
    let mut workbook = workbook_with_attributes_at_the_edges()?;
    apply(&mut workbook, &add_rows(3, 1))?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(view.row_attrs().count(), 0);
    Ok(())
}

#[test]
fn the_attributes_of_a_column_pushed_off_the_sheet_are_dropped() -> TestResult {
    let mut workbook = workbook_with_attributes_at_the_edges()?;
    apply(&mut workbook, &add_columns(1, 1))?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(view.column_attrs().count(), 0);
    Ok(())
}

#[test]
fn the_styles_of_cells_pushed_off_the_sheet_are_dropped() -> TestResult {
    let mut workbook = workbook_with_attributes_at_the_edges()?;
    apply(&mut workbook, &add_rows(3, 1))?;
    apply(&mut workbook, &add_columns(1, 1))?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(view.styled_cells().count(), 0);
    Ok(())
}

fn duplicate(sheet: &str, name: Option<&str>, position: usize) -> Operation {
    Operation::DuplicateSheet {
        sheet: sheet.to_owned(),
        name: name.map(str::to_owned),
        position,
    }
}

fn named(workbook: &mut Workbook, name: &str, scope: Option<usize>, expression: &str) {
    workbook.define_name(sheetrs_core::NamedExpression {
        name: name.to_owned(),
        scope,
        expression: expression.to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
}

/// A sheet `A` with an array formula over `A2:A4`, a merged area over `B5:C6` and a conditional format, copied to `X`.
fn workbook_with_a_copy_of_a_sheet_with_arrays_and_areas()
-> Result<Workbook, Box<dyn std::error::Error>> {
    use sheetrs_core::{ConditionOperator, ConditionalEntry, ConditionalFormat};
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("A");
    builder.fill_array(
        CellPos { row: 1, col: 0 },
        CellPos { row: 3, col: 0 },
        "ROW(1:3)",
    )?;
    assert!(builder.add_merged_area(CellPos { row: 4, col: 1 }, CellPos { row: 5, col: 2 }));
    builder.add_conditional_format(ConditionalFormat {
        areas: Vec::new(),
        entries: vec![ConditionalEntry::Condition {
            operator: ConditionOperator::Greater,
            first: "1".to_owned(),
            second: String::new(),
            style: None,
        }],
    });
    builder.finish();
    apply(&mut workbook, &duplicate("A", Some("X"), 1))?;
    Ok(workbook)
}

#[test]
fn a_copy_keeps_the_arrays() -> TestResult {
    let workbook = workbook_with_a_copy_of_a_sheet_with_arrays_and_areas()?;
    let original = workbook.sheet("A").ok_or("no sheet")?;
    let copy = workbook.sheet("X").ok_or("no copy")?;
    assert_eq!(
        copy.array_areas(),
        [(CellPos { row: 1, col: 0 }, CellPos { row: 3, col: 0 })]
    );
    assert_eq!(copy.array_areas(), original.array_areas());
    Ok(())
}

#[test]
fn a_copy_keeps_the_merged_areas() -> TestResult {
    let workbook = workbook_with_a_copy_of_a_sheet_with_arrays_and_areas()?;
    let copy = workbook.sheet("X").ok_or("no copy")?;
    assert_eq!(
        copy.merged_areas(),
        [(CellPos { row: 4, col: 1 }, CellPos { row: 5, col: 2 })]
    );
    Ok(())
}

#[test]
fn a_copy_keeps_the_conditional_formats() -> TestResult {
    let workbook = workbook_with_a_copy_of_a_sheet_with_arrays_and_areas()?;
    let original = workbook.sheet("A").ok_or("no sheet")?;
    let copy = workbook.sheet("X").ok_or("no copy")?;
    assert_eq!(copy.conditional_formats(), original.conditional_formats());
    assert_eq!(copy.conditional_formats().len(), 1);
    Ok(())
}

#[test]
fn the_arrays_of_a_copy_move_with_the_copy_alone() -> TestResult {
    let mut workbook = workbook_with_a_copy_of_a_sheet_with_arrays_and_areas()?;
    apply(&mut workbook, &ops::insert_rows("X", 0..2))?;
    let copy = workbook.sheet("X").ok_or("no copy")?;
    let original = workbook.sheet("A").ok_or("no sheet")?;
    assert_eq!(
        copy.array_areas(),
        [(CellPos { row: 3, col: 0 }, CellPos { row: 5, col: 0 })]
    );
    assert_eq!(
        original.array_areas(),
        [(CellPos { row: 1, col: 0 }, CellPos { row: 3, col: 0 })]
    );
    Ok(())
}

/// A very hidden sheet `A` with attributes, styles and a formula, and a sheet `S2` with a shared formula, copied to `X`
/// and `Y`.
fn workbook_with_copies_of_a_sheet_and_of_a_shared_formula()
-> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("A");
    builder.set_row_attrs(1, &line(true, Some(30.0)));
    builder.set_column_attrs(2, 3, &line(false, Some(12.0)));
    builder.set_cell_style(CellPos { row: 0, col: 0 }, 7);
    for (row, number) in [(0, 1.0), (1, 2.0)] {
        builder.set(
            CellPos { row, col: 0 },
            &Cell {
                value: Value::Number(number),
                formula: None,
                stale: false,
            },
        )?;
    }
    builder.set(
        CellPos { row: 0, col: 1 },
        &Cell {
            value: Value::Number(3.0),
            formula: Some(Formula::Text("SUM(A1:A2)+A!A1".to_owned())),
            stale: false,
        },
    )?;
    builder.set_visibility(sheetrs_core::Visibility::VeryHidden);
    builder.finish();
    shared_sheet(&mut workbook)?;
    apply(&mut workbook, &duplicate("A", Some("X"), 1))?;
    apply(&mut workbook, &duplicate("S2", Some("Y"), 99))?;
    Ok(workbook)
}

#[test]
fn copies_are_placed_at_their_position() -> TestResult {
    let workbook = workbook_with_copies_of_a_sheet_and_of_a_shared_formula()?;
    assert_eq!(sheet_names(&workbook), ["A", "X", "S2", "Y"]);
    Ok(())
}

#[test]
fn the_copy_of_a_very_hidden_sheet_is_visible() -> TestResult {
    let workbook = workbook_with_copies_of_a_sheet_and_of_a_shared_formula()?;
    assert_eq!(
        workbook.sheet("X").ok_or("no copy")?.visibility(),
        sheetrs_core::Visibility::Visible
    );
    Ok(())
}

#[test]
fn the_original_of_a_copied_very_hidden_sheet_stays_hidden() -> TestResult {
    let workbook = workbook_with_copies_of_a_sheet_and_of_a_shared_formula()?;
    assert_eq!(
        workbook.sheet("A").ok_or("no sheet")?.visibility(),
        sheetrs_core::Visibility::VeryHidden
    );
    Ok(())
}

#[test]
fn a_copy_keeps_the_text_of_its_formulas() -> TestResult {
    let workbook = workbook_with_copies_of_a_sheet_and_of_a_shared_formula()?;
    assert_eq!(
        formula_text(&workbook, "X", 0, 1).as_deref(),
        Some("SUM(A1:A2)+A!A1"),
        "the reference by name is still to the original"
    );
    Ok(())
}

#[test]
fn a_copy_has_no_opaque_parts() -> TestResult {
    let workbook = workbook_with_copies_of_a_sheet_and_of_a_shared_formula()?;
    assert_eq!(workbook.sheet("X").ok_or("no copy")?.opaque(), None);
    Ok(())
}

#[test]
fn a_copy_keeps_the_attributes_of_its_rows() -> TestResult {
    let workbook = workbook_with_copies_of_a_sheet_and_of_a_shared_formula()?;
    let copy = workbook.sheet("X").ok_or("no copy")?;
    let rows: Vec<_> = copy.row_attrs().collect();
    assert_eq!(rows, [(1, 1, &line(true, Some(30.0)))]);
    Ok(())
}

#[test]
fn a_copy_keeps_the_attributes_of_its_columns() -> TestResult {
    let workbook = workbook_with_copies_of_a_sheet_and_of_a_shared_formula()?;
    let copy = workbook.sheet("X").ok_or("no copy")?;
    let columns: Vec<_> = copy.column_attrs().collect();
    assert_eq!(columns, [(2, 3, &line(false, Some(12.0)))]);
    Ok(())
}

#[test]
fn a_copy_keeps_the_styles_of_its_cells() -> TestResult {
    let workbook = workbook_with_copies_of_a_sheet_and_of_a_shared_formula()?;
    let copy = workbook.sheet("X").ok_or("no copy")?;
    assert_eq!(
        copy.styled_cells()
            .map(|(_, style)| style)
            .collect::<Vec<_>>(),
        [7]
    );
    Ok(())
}

#[test]
fn the_shared_formula_of_a_copy_reads_as_the_one_of_the_sheet() -> TestResult {
    let workbook = workbook_with_copies_of_a_sheet_and_of_a_shared_formula()?;
    let shared = workbook.sheet("Y").ok_or("no copy")?;
    assert_eq!(shared.shared_anchor(0), Some(CellPos { row: 0, col: 1 }));
    assert!(matches!(
        shared
            .get(CellPos { row: 19, col: 1 })
            .ok_or("no cell")?
            .formula,
        Some(FormulaRef::Shared { index: 0 })
    ));
    Ok(())
}

type ScopedName = (String, String, String);

/// The names of a workbook of three sheets after `B` is copied to `X`, as (scope, name, expression)
/// sorted, and the names that the workbook had.
fn names_after_copying_b() -> Result<Vec<ScopedName>, Box<dyn std::error::Error>> {
    let mut workbook = workbook_of_three()?;
    named(&mut workbook, "own", Some(1), "B!$A$1");
    named(&mut workbook, "other", Some(1), "C!$A$1");
    named(&mut workbook, "shadowed", Some(1), "B!$A$3");
    named(&mut workbook, "both", None, "B!$A$2");
    named(&mut workbook, "elsewhere", None, "A!$A$1");
    named(&mut workbook, "shadowed", None, "B!$A$4");
    named(&mut workbook, "of_c", Some(2), "B!$A$1");
    apply(&mut workbook, &duplicate("B", Some("X"), 1))?;
    let sheets = sheet_names(&workbook);
    let mut found: Vec<ScopedName> = workbook
        .names()
        .iter()
        .map(|name| {
            (
                name.scope.map_or_else(String::new, |at| sheets[at].clone()),
                name.name.clone(),
                name.expression.replace('\'', ""),
            )
        })
        .collect();
    found.sort();
    Ok(found)
}

fn scoped(scope: &str, name: &str, expression: &str) -> ScopedName {
    (scope.to_owned(), name.to_owned(), expression.to_owned())
}

#[test]
fn sheet_copy_places_the_copy_at_its_position() -> TestResult {
    let mut workbook = workbook_of_three()?;
    apply(&mut workbook, &duplicate("B", Some("X"), 1))?;
    assert_eq!(sheet_names(&workbook), ["A", "X", "B", "C"]);
    Ok(())
}

#[test]
fn sheet_copy_leaves_the_names_that_were_there() -> TestResult {
    let before: Vec<ScopedName> = names_after_copying_b()?
        .into_iter()
        .filter(|(scope, ..)| scope != "X")
        .collect();
    let expected: Vec<ScopedName> = vec![
        scoped("", "both", "B!$A$2"),
        scoped("", "elsewhere", "A!$A$1"),
        scoped("", "shadowed", "B!$A$4"),
        scoped("B", "other", "C!$A$1"),
        scoped("B", "own", "B!$A$1"),
        scoped("B", "shadowed", "B!$A$3"),
        scoped("C", "of_c", "B!$A$1"),
    ];
    assert_eq!(before, expected);
    Ok(())
}

#[test]
fn sheet_copy_takes_the_names_of_the_sheet_with_its_own_references_on_the_copy() -> TestResult {
    let copied: Vec<ScopedName> = names_after_copying_b()?
        .into_iter()
        .filter(|(scope, name, _)| scope == "X" && matches!(name.as_str(), "own" | "shadowed"))
        .collect();
    assert_eq!(
        copied,
        [
            scoped("X", "own", "X!$A$1"),
            scoped("X", "shadowed", "X!$A$3")
        ]
    );
    Ok(())
}

#[test]
fn sheet_copy_takes_the_global_names_that_read_the_sheet_as_names_of_the_copy() -> TestResult {
    let copied: Vec<ScopedName> = names_after_copying_b()?
        .into_iter()
        .filter(|(scope, name, _)| scope == "X" && name == "both")
        .collect();
    assert_eq!(copied, [scoped("X", "both", "X!$A$2")]);
    Ok(())
}

/// The name of the sheet reads another sheet by its place: `C` was at the place that is now `B`'s.
#[test]
fn a_copied_name_that_reads_another_sheet_reads_the_place_that_sheet_had() -> TestResult {
    let copied: Vec<ScopedName> = names_after_copying_b()?
        .into_iter()
        .filter(|(scope, name, _)| scope == "X" && name == "other")
        .collect();
    assert_eq!(copied, [scoped("X", "other", "B!$A$1")]);
    Ok(())
}

#[test]
fn sheet_copy_does_not_take_a_global_name_that_does_not_read_the_sheet() -> TestResult {
    let copied: Vec<String> = names_after_copying_b()?
        .into_iter()
        .filter(|(scope, ..)| scope == "X")
        .map(|(_, name, _)| name)
        .collect();
    assert_eq!(copied, ["both", "other", "own", "shadowed"]);
    Ok(())
}

/// The names of the copy `X` of `B`, as (name, expression) sorted, in a workbook whose names cover
/// `B` and read each other.
fn names_of_the_copy_of_b() -> Result<Vec<(String, String)>, Box<dyn std::error::Error>> {
    let mut workbook = workbook_of_three()?;
    named(&mut workbook, "base", None, "B!$A$1");
    named(&mut workbook, "chain", None, "base");
    named(&mut workbook, "mid", None, "A:C!$A$1");
    named(&mut workbook, "cellname", Some(1), "B!$A$2");
    named(&mut workbook, "bare", Some(1), "base");
    named(&mut workbook, "unrelated", None, "A!$A$1");
    apply(&mut workbook, &duplicate("B", Some("X"), 99))?;
    let sheets = sheet_names(&workbook);
    let mut copies: Vec<(String, String)> = workbook
        .names()
        .iter()
        .filter(|name| name.scope.is_some_and(|at| sheets[at] == "X"))
        .map(|name| (name.name.clone(), name.expression.replace('\'', "")))
        .collect();
    copies.sort();
    Ok(copies)
}

fn pair(name: &str, expression: &str) -> (String, String) {
    (name.to_owned(), expression.to_owned())
}

#[test]
fn sheet_copy_takes_the_names_that_cover_the_sheet_with_the_copy_in_their_cells() -> TestResult {
    let copies: Vec<(String, String)> = names_of_the_copy_of_b()?
        .into_iter()
        .filter(|(name, _)| matches!(name.as_str(), "base" | "cellname"))
        .collect();
    assert_eq!(copies, [pair("base", "X!$A$1"), pair("cellname", "X!$A$2")]);
    Ok(())
}

#[test]
fn sheet_copy_takes_the_names_that_read_them_as_they_are_written() -> TestResult {
    let copies: Vec<(String, String)> = names_of_the_copy_of_b()?
        .into_iter()
        .filter(|(name, _)| matches!(name.as_str(), "chain" | "mid"))
        .collect();
    assert_eq!(copies, [pair("chain", "base"), pair("mid", "A:C!$A$1")]);
    Ok(())
}

#[test]
fn sheet_copy_takes_no_other_name() -> TestResult {
    let names: Vec<String> = names_of_the_copy_of_b()?
        .into_iter()
        .map(|(name, _)| name)
        .collect();
    assert_eq!(names, ["base", "cellname", "chain", "mid"]);
    Ok(())
}

#[test]
fn copy_marks_every_formula() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(2.0), Some("A1+1"), false),
        ],
    )?;
    shared_sheet(&mut workbook)?;
    apply(&mut workbook, &duplicate("S1", None, 0))?;
    for sheet in ["S1", "S1_2", "S2"] {
        let view = workbook.sheet(sheet).ok_or("no sheet")?;
        let stale: Vec<bool> = view
            .cells_by_column()
            .filter(|(_, cell)| cell.formula.is_some())
            .map(|(_, cell)| cell.stale)
            .collect();
        assert!(
            !stale.is_empty() && stale.iter().all(|stale| *stale),
            "{sheet}"
        );
    }
    Ok(())
}

#[test]
fn unnamed_copy_takes_first_free_number() -> TestResult {
    let mut workbook = workbook_of_three()?;
    for name in ["b_3", "B_5"] {
        apply(&mut workbook, &duplicate("A", Some(name), 99))?;
    }
    for _ in 0..3 {
        apply(&mut workbook, &duplicate("B", None, 99))?;
    }
    apply(&mut workbook, &duplicate("B_2", None, 0))?;
    assert_eq!(
        sheet_names(&workbook),
        ["B_2_2", "A", "B", "C", "b_3", "B_5", "B_2", "B_4", "B_6"]
    );
    Ok(())
}

fn workbook_of_three_with_a_name_in_b() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = workbook_of_three()?;
    named(&mut workbook, "n", Some(1), "B!$A$1");
    Ok(workbook)
}

#[test]
fn a_copy_named_as_a_sheet_that_exists_is_refused() -> TestResult {
    let mut workbook = workbook_of_three_with_a_name_in_b()?;
    for name in ["c", "B"] {
        let result = apply(&mut workbook, &duplicate("B", Some(name), 0));
        assert!(matches!(result, Err(Error::SheetExists(_))), "{name}");
    }
    Ok(())
}

#[test]
fn a_copy_with_an_invalid_name_is_refused() -> TestResult {
    let mut workbook = workbook_of_three_with_a_name_in_b()?;
    for name in ["", "a/b", "'q", "q'", "a]b"] {
        let result = apply(&mut workbook, &duplicate("B", Some(name), 0));
        assert!(
            matches!(result, Err(Error::InvalidSheetName { .. })),
            "{name:?}"
        );
    }
    Ok(())
}

#[test]
fn a_copy_of_a_missing_sheet_is_refused() -> TestResult {
    let mut workbook = workbook_of_three_with_a_name_in_b()?;
    for name in [Some("Z"), None] {
        let result = apply(&mut workbook, &duplicate("Missing", name, 0));
        assert!(matches!(result, Err(Error::NoSuchSheet(_))));
    }
    Ok(())
}

#[test]
fn a_copy_of_a_missing_sheet_changes_nothing() -> TestResult {
    let mut workbook = workbook_of_three_with_a_name_in_b()?;
    let before = workbook.fingerprint();
    let _ = apply(&mut workbook, &duplicate("Missing", None, 0));
    assert_eq!(workbook.fingerprint(), before);
    Ok(())
}

#[test]
fn a_copy_with_a_refused_name_stays_under_the_default_name() -> TestResult {
    for name in ["c", "a/b"] {
        let mut workbook = workbook_of_three_with_a_name_in_b()?;
        let _ = apply(&mut workbook, &duplicate("B", Some(name), 0));
        assert_eq!(sheet_names(&workbook), ["B_2", "A", "B", "C"], "{name}");
    }
    Ok(())
}

#[test]
fn a_copy_may_have_an_apostrophe_inside_its_name() -> TestResult {
    let mut workbook = workbook_of_three_with_a_name_in_b()?;
    apply(&mut workbook, &duplicate("B", Some("it's"), 0))?;
    assert_eq!(sheet_names(&workbook).len(), 4);
    Ok(())
}

#[test]
fn plan_recalculates_after_copy() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Number(0.0), Some("1+2"), true)],
    )?;
    let to_values = || ops::to_values("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 });
    sheetrs_ops::execute(
        &mut workbook,
        &[to_values(), duplicate("S1", Some("S2"), 1), to_values()],
        sheetrs_calc::Clock::Fixed(45_000.0),
        &sheetrs_ops::Clipboard::new(),
    )?;
    assert_eq!(
        cell(&workbook, 0, 0).ok_or("gone")?.value,
        Value::Number(3.0)
    );
    Ok(())
}

/// The workbook of `put`, as XLSX writes it and reads it back, so that its sheet has the part
/// around its cells that the model carries.
fn through_xlsx(workbook: &Workbook) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut bytes)?;
    bytes.set_position(0);
    Ok(sheetrs_xlsx::read(bytes)?)
}

/// The workbook of `put`, as ODS writes it and reads it back.
fn through_ods(workbook: &Workbook) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(workbook, &mut bytes)?;
    bytes.set_position(0);
    Ok(sheetrs_ods::read(bytes)?)
}

/// The attributes of the columns of the sheet `S1`: first, last, whether hidden and the width.
fn cols_of(workbook: &Workbook) -> Vec<(u32, u32, bool, Option<f64>)> {
    workbook.sheet("S1").map_or_default(|view| {
        view.column_attrs()
            .map(|(first, last, attrs)| {
                (
                    first,
                    last,
                    attrs.visibility.is_hidden(),
                    attrs
                        .size
                        .map(|size| (size.in_characters() * 100.0).round() / 100.0),
                )
            })
            .collect()
    })
}

fn columns_of(runs: &[(u32, u32)], hide: bool) -> Operation {
    let (sheet, runs) = ("S1".to_owned(), runs.to_vec());
    if hide {
        ops::hide_columns(&sheet, lines(&runs))
    } else {
        ops::show_columns(&sheet, lines(&runs))
    }
}

fn memory() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 7, Value::Number(1.0), None, false)])?;
    Ok(workbook)
}

fn framed_workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    through_xlsx(&memory()?)
}

/// A workbook with a width of 20 and a hidden state on four columns, written as each format.
fn workbooks_with_columns() -> Result<Vec<Workbook>, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.set(
        CellPos { row: 0, col: 7 },
        &Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        },
    )?;
    builder.set_column_attrs(0, 3, &line(false, Some(111.0)));
    builder.finish();
    Ok(vec![
        workbook.clone(),
        through_xlsx(&workbook)?,
        through_ods(&workbook)?,
    ])
}

#[test]
fn columns_are_hidden_in_any_workbook() -> TestResult {
    for mut workbook in [memory()?, framed_workbook()?, through_ods(&memory()?)?] {
        assert_eq!(cols_of(&workbook), []);
        apply(&mut workbook, &columns_of(&[(1, 2), (5, 1)], true))?;
        assert_eq!(cols_of(&workbook), [(1, 2, true, None), (5, 5, true, None)]);
    }
    Ok(())
}

#[test]
fn columns_are_shown_in_any_workbook() -> TestResult {
    for mut workbook in [memory()?, framed_workbook()?, through_ods(&memory()?)?] {
        apply(&mut workbook, &columns_of(&[(1, 2), (5, 1)], true))?;
        apply(&mut workbook, &columns_of(&[(2, 1)], false))?;
        assert_eq!(cols_of(&workbook), [(1, 1, true, None), (5, 5, true, None)]);
    }
    Ok(())
}

#[test]
fn hidden_columns_survive_writing_and_reading_again() -> TestResult {
    let mut workbook = framed_workbook()?;
    apply(&mut workbook, &columns_of(&[(1, 2), (5, 1)], true))?;
    for written in [through_xlsx(&workbook)?, through_ods(&workbook)?] {
        assert_eq!(
            written.sheet("S1").map(|view| view.column_attrs().count()),
            Some(2)
        );
        let columns = cols_of(&written);
        assert_eq!(
            columns.iter().map(|c| (c.0, c.1, c.2)).collect::<Vec<_>>(),
            [(1, 2, true), (5, 5, true)]
        );
    }
    Ok(())
}

#[test]
fn columns_given_as_filtered_are_hidden_as_any_hidden_column() -> TestResult {
    let mut workbook = framed_workbook()?;
    let filtered = LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    };
    workbook.replace_column_attrs(0, 1, 2, &filtered)?;
    assert_eq!(cols_of(&workbook), [(1, 2, true, None)]);
    apply(&mut workbook, &columns_of(&[(1, 2)], true))?;
    assert_eq!(cols_of(&workbook), [(1, 2, true, None)]);
    Ok(())
}

#[test]
fn columns_given_as_filtered_are_shown_as_any_hidden_column() -> TestResult {
    let mut workbook = framed_workbook()?;
    let filtered = LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    };
    workbook.replace_column_attrs(0, 1, 2, &filtered)?;
    apply(&mut workbook, &columns_of(&[(1, 2)], false))?;
    assert_eq!(cols_of(&workbook), []);
    Ok(())
}

#[test]
fn showing_visible_columns_changes_nothing() -> TestResult {
    let mut workbook = framed_workbook()?;
    apply(&mut workbook, &columns_of(&[(0, 10)], false))?;
    assert_eq!(cols_of(&workbook), []);
    apply(&mut workbook, &columns_of(&[(1, 1)], true))?;
    let before = cols_of(&workbook);
    apply(&mut workbook, &columns_of(&[(0, 1), (2, 5)], false))?;
    assert_eq!(cols_of(&workbook), before);
    Ok(())
}

#[test]
fn hiding_hidden_columns_changes_nothing() -> TestResult {
    let mut workbook = framed_workbook()?;
    apply(&mut workbook, &columns_of(&[(1, 1)], true))?;
    let before = cols_of(&workbook);
    apply(&mut workbook, &columns_of(&[(1, 1)], true))?;
    assert_eq!(cols_of(&workbook), before);
    Ok(())
}

/// The columns `B:C` hidden in a workbook framed by XLSX.
fn workbook_with_hidden_columns() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = framed_workbook()?;
    apply(&mut workbook, &columns_of(&[(1, 2)], true))?;
    Ok(workbook)
}

#[test]
fn hidden_columns_grow_with_an_insertion_inside_them() -> TestResult {
    let mut workbook = workbook_with_hidden_columns()?;
    apply(&mut workbook, &ops::insert_columns("S1", 2..3))?;
    assert_eq!(cols_of(&workbook), [(1, 3, true, None)]);
    Ok(())
}

#[test]
fn hidden_columns_stay_with_an_insertion_after_them() -> TestResult {
    let mut workbook = workbook_with_hidden_columns()?;
    apply(&mut workbook, &ops::insert_columns("S1", 3..4))?;
    assert_eq!(cols_of(&workbook), [(1, 2, true, None)]);
    Ok(())
}

#[test]
fn hidden_columns_move_with_a_deletion_before_them() -> TestResult {
    let mut workbook = workbook_with_hidden_columns()?;
    apply(&mut workbook, &ops::delete_columns("S1", 0..1))?;
    assert_eq!(cols_of(&workbook), [(0, 1, true, None)]);
    Ok(())
}

#[test]
fn hidden_columns_go_with_a_deletion_that_covers_them() -> TestResult {
    let mut workbook = workbook_with_hidden_columns()?;
    apply(&mut workbook, &ops::delete_columns("S1", 0..3))?;
    assert_eq!(cols_of(&workbook), []);
    Ok(())
}

#[test]
fn hiding_columns_keeps_their_widths() -> TestResult {
    for mut workbook in workbooks_with_columns()? {
        let width = Some(20.0);
        apply(&mut workbook, &columns_of(&[(2, 4)], true))?;
        assert_eq!(
            cols_of(&workbook),
            [
                (0, 1, false, width),
                (2, 3, true, width),
                (4, 5, true, None)
            ]
        );
    }
    Ok(())
}

#[test]
fn showing_columns_rejoins_the_runs_that_hiding_split() -> TestResult {
    for mut workbook in workbooks_with_columns()? {
        let width = Some(20.0);
        apply(&mut workbook, &columns_of(&[(2, 4)], true))?;
        apply(&mut workbook, &columns_of(&[(2, 4)], false))?;
        assert_eq!(cols_of(&workbook), [(0, 3, false, width)]);
    }
    Ok(())
}

#[test]
fn columns_beyond_the_sheet_are_refused_and_change_nothing() -> TestResult {
    let mut workbook = framed_workbook()?;
    apply(&mut workbook, &columns_of(&[(1, 1)], true))?;
    let before = cols_of(&workbook);
    assert!(matches!(
        apply(&mut workbook, &columns_of(&[(2, 1), (16_383, 2)], true)),
        Err(Error::SpanBeyondSheet)
    ));
    assert_eq!(cols_of(&workbook), before);
    Ok(())
}

#[test]
fn the_last_column_of_the_sheet_is_hidden() -> TestResult {
    let mut workbook = framed_workbook()?;
    apply(&mut workbook, &columns_of(&[(16_383, 1)], true))?;
    assert!(cols_of(&workbook).contains(&(16_383, 16_383, true, None)));
    Ok(())
}

#[test]
fn showing_columns_of_a_missing_sheet_is_reported() -> TestResult {
    let mut workbook = framed_workbook()?;
    assert!(matches!(
        apply(&mut workbook, &ops::show_columns("X", 0..1)),
        Err(Error::NoSuchSheet(_))
    ));
    Ok(())
}

#[test]
fn hiding_columns_changes_no_formula_or_mark() -> TestResult {
    let mut workbook = framed_workbook()?;
    let to_values = || ops::to_values("S1", CellPos { row: 0, col: 7 }, CellPos { row: 0, col: 7 });
    let cells = |workbook: &Workbook| {
        workbook.sheet("S1").map_or_default(|view| {
            view.cells()
                .map(|(pos, cell)| (pos, cell.to_cell()))
                .collect::<Vec<_>>()
        })
    };
    let before = cells(&workbook);
    sheetrs_ops::execute(
        &mut workbook,
        &[columns_of(&[(0, 3)], true), to_values()],
        sheetrs_calc::Clock::Fixed(45_000.0),
        &sheetrs_ops::Clipboard::new(),
    )?;
    assert_eq!(cells(&workbook), before);
    Ok(())
}

#[test]
fn width_through_ods_keeps_hundredths() -> TestResult {
    let mut workbook = memory()?;
    workbook.replace_column_attrs(
        0,
        1,
        1,
        &LineAttrs {
            size: Some(Size::Characters(8.43)),
            custom: true,
            ..LineAttrs::default()
        },
    )?;
    let back = through_xlsx(&through_ods(&workbook)?)?;
    let width = back
        .sheet("S1")
        .and_then(|view| view.column_attrs_at(1))
        .and_then(|attrs| attrs.size)
        .ok_or("no width")?;
    assert_eq!(width.in_characters(), 8.43);
    Ok(())
}

/// A workbook read from ODS with column `B` and rows `3:4` hidden, written and read again.
fn workbook_with_lines_hidden_through_ods() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = through_ods(&{
        let mut book = Workbook::new();
        put(&mut book, &[(0, 0, Value::Number(1.0), None, false)])?;
        book
    })?;
    apply(&mut workbook, &columns_of(&[(1, 1)], true))?;
    apply(&mut workbook, &ops::hide_rows("S1", 2..4))?;
    through_ods(&workbook)
}

#[test]
fn hidden_columns_are_written_in_ods() -> TestResult {
    let written = workbook_with_lines_hidden_through_ods()?;
    assert_eq!(cols_of(&written), [(1, 1, true, None)]);
    Ok(())
}

#[test]
fn hidden_rows_are_written_in_ods() -> TestResult {
    let written = workbook_with_lines_hidden_through_ods()?;
    let rows: Vec<_> = written
        .sheet("S1")
        .ok_or("no sheet")?
        .row_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.visibility.is_hidden()))
        .collect();
    assert_eq!(rows, [(2, 3, true)]);
    Ok(())
}

fn visibilities_of_s1(workbook: &Workbook) -> Result<Vec<(u32, u32, LineVisibility)>, TestError> {
    Ok(workbook
        .sheet("S1")
        .ok_or("no sheet")?
        .row_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.visibility))
        .collect())
}

type TestError = Box<dyn std::error::Error>;

/// Rows `2:3` filtered and the row `3` hidden by hand, as the rows of the sheet `S1` hold them.
fn workbook_with_filtered_and_hidden_rows() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    workbook.replace_row_attrs(0, 1, 2, &filtered_line())?;
    apply(&mut workbook, &ops::hide_rows("S1", 2..4))?;
    Ok(workbook)
}

#[test]
fn hiding_leaves_a_filtered_row_as_it_was_and_hides_the_others_by_hand() -> TestResult {
    use LineVisibility::{Filtered, Hidden};
    let workbook = workbook_with_filtered_and_hidden_rows()?;
    assert_eq!(
        visibilities_of_s1(&workbook)?,
        [(1, 2, Filtered), (3, 3, Hidden)]
    );
    Ok(())
}

#[test]
fn filtered_rows_are_written_as_filtered_and_hidden_in_ods() -> TestResult {
    use LineVisibility::{Filtered, Hidden};
    let workbook = workbook_with_filtered_and_hidden_rows()?;
    assert_eq!(
        visibilities_of_s1(&through_ods(&workbook)?)?,
        [(1, 2, Filtered), (3, 3, Hidden)]
    );
    Ok(())
}

#[test]
fn filtered_rows_are_written_as_hidden_in_xlsx() -> TestResult {
    use LineVisibility::Hidden;
    let workbook = workbook_with_filtered_and_hidden_rows()?;
    assert_eq!(
        visibilities_of_s1(&through_xlsx(&workbook)?)?,
        [(1, 3, Hidden)]
    );
    Ok(())
}

/// A workbook for the clipboard: two sheets, formulas that read inside and outside A1:C2 of the
/// first, a style on A1, a formatted text on B1 and two names.
fn clip_book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut first = workbook.sheet_builder("S1");
    let cells: [(u32, u32, Value, Option<&str>); 11] = [
        (0, 0, Value::Number(1.0), None),
        (0, 1, Value::Number(2.0), None),
        (0, 2, Value::Number(3.0), None),
        (1, 0, Value::Number(3.0), Some("A1+B1")),
        (1, 1, Value::Number(3.0), Some("$A$1+B1")),
        (1, 2, Value::Number(11.0), Some("S2!A1+1")),
        (0, 4, Value::Number(3.0), Some("A1+B1")),
        (1, 4, Value::Number(9.0), Some("SUM(A1:B2)")),
        (2, 4, Value::Number(7.0), Some("SUM(A1:A9)")),
        (3, 4, Value::Number(11.0), Some("C2")),
        (4, 4, Value::Number(5.0), Some("S2!A1+5")),
    ];
    for (row, col, value, formula) in cells {
        first.set(
            CellPos { row, col },
            &Cell {
                value,
                formula: formula.map(|text| Formula::Text(text.to_owned())),
                stale: false,
            },
        )?;
    }
    first.set_cell_style(CellPos { row: 0, col: 0 }, 7);
    first.set_rich_text(CellPos { row: 0, col: 1 }, "2", "<r>2</r>");
    first.finish();
    let mut second = workbook.sheet_builder("S2");
    for (row, col, value, formula) in [
        (0, 0, Value::Number(10.0), None),
        (0, 1, Value::Number(12.0), Some("S1!A1+S1!C2")),
    ] {
        second.set(
            CellPos { row, col },
            &Cell {
                value,
                formula: formula.map(|text: &str| Formula::Text(text.to_owned())),
                stale: false,
            },
        )?;
    }
    second.finish();
    for (name, expression) in [("block", "S1!$A$1:$B$2"), ("part", "S1!$A$1:$D$1")] {
        workbook.define_name_replacing(sheetrs_core::NamedExpression {
            name: name.to_owned(),
            scope: None,
            expression: expression.to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }
    Ok(workbook)
}

fn rect(sheet: &str, first: (u32, u32), last: (u32, u32)) -> sheetrs_ops::Reference {
    sheetrs_ops::CellsRef {
        sheet: sheet.to_owned(),
        first: CellPos {
            row: first.0,
            col: first.1,
        },
        last: CellPos {
            row: last.0,
            col: last.1,
        },
    }
    .into()
}

fn run(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    operations: &[Operation],
) -> Result<(), Error> {
    for operation in operations {
        sheetrs_ops::apply(workbook, operation, sheetrs_ops::Clock::Local, clipboard)?;
    }
    Ok(())
}

fn copy(target: sheetrs_ops::Reference) -> Operation {
    Operation::Copy {
        target: (target).into(),
    }
}

fn cut(target: sheetrs_ops::Reference) -> Operation {
    Operation::Cut {
        target: (target).into(),
    }
}

fn paste(target: sheetrs_ops::Reference) -> Operation {
    Operation::Paste {
        target: (target).into(),
    }
}

fn shifting_paste(target: sheetrs_ops::Reference, shift: PasteShift) -> Operation {
    Operation::PasteSpecial {
        target: (target).into(),
        options: PasteSpecial {
            what: PasteWhat::ALL,
            operation: None,
            skip_empty: false,
            transpose: false,
            shift: Some(shift),
        },
    }
}

fn held(workbook: &Workbook, sheet: &str, row: u32, col: u32) -> (Value, Option<String>) {
    let at = CellPos { row, col };
    let value = workbook
        .sheet(sheet)
        .and_then(|view| view.get(at))
        .map_or(Value::Empty, |cell| cell.to_cell().value);
    (value, formula_text(workbook, sheet, row, col))
}

fn clip_formula(workbook: &Workbook, sheet: &str, row: u32, col: u32) -> Option<String> {
    held(workbook, sheet, row, col).1
}

fn styled(workbook: &Workbook, sheet: &str) -> Vec<(u32, u32, u32)> {
    workbook.sheet(sheet).map_or_default(|view| {
        view.styled_cells()
            .map(|(pos, style)| (pos.row, pos.col, style))
            .collect()
    })
}

fn name_expression(workbook: &Workbook, name: &str) -> Option<String> {
    workbook
        .names()
        .iter()
        .find(|found| found.name == name)
        .map(|found| found.expression.clone())
}

/// The workbook of `clip_book` with `A1:C2` of `S1` copied to `A6`.
fn clip_book_with_a_copy_pasted() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(rect("S1", (0, 0), (1, 2))), paste(cell_at("S1", 5, 0))],
    )?;
    Ok(workbook)
}

#[test]
fn a_pasted_copy_holds_the_value_of_the_cell_it_copies() -> TestResult {
    let workbook = clip_book_with_a_copy_pasted()?;
    assert_eq!(held(&workbook, "S1", 5, 0), (Value::Number(1.0), None));
    Ok(())
}

#[test]
fn a_pasted_copy_reads_from_its_new_place() -> TestResult {
    let workbook = clip_book_with_a_copy_pasted()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 6, 0).as_deref(),
        Some("A6+B6")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 6, 1).as_deref(),
        Some("$A$1+B6")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 6, 2).as_deref(),
        Some("'S2'!A6+1")
    );
    Ok(())
}

#[test]
fn a_copy_leaves_the_source_and_what_reads_it_as_they_were() -> TestResult {
    let workbook = clip_book_with_a_copy_pasted()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 0).as_deref(),
        Some("A1+B1")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 4).as_deref(),
        Some("SUM(A1:B2)")
    );
    Ok(())
}

#[test]
fn a_pasted_copy_takes_the_styles_of_its_cells() -> TestResult {
    let workbook = clip_book_with_a_copy_pasted()?;
    assert_eq!(styled(&workbook, "S1"), vec![(0, 0, 7), (5, 0, 7)]);
    Ok(())
}

#[test]
fn a_pasted_copy_takes_the_rich_text_of_its_cells() -> TestResult {
    let workbook = clip_book_with_a_copy_pasted()?;
    assert_eq!(
        workbook
            .sheet("S1")
            .and_then(|view| view.rich_text(CellPos { row: 5, col: 1 })),
        Some(("2", "<r>2</r>"))
    );
    Ok(())
}

#[test]
fn copy_other_sheet_reads_sheet() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(rect("S1", (0, 0), (1, 2))), paste(cell_at("S2", 4, 1))],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S2", 5, 1).as_deref(),
        Some("B5+C5")
    );
    assert_eq!(
        clip_formula(&workbook, "S2", 5, 2).as_deref(),
        Some("$A$1+C5")
    );
    assert_eq!(
        clip_formula(&workbook, "S2", 5, 3).as_deref(),
        Some("'S2'!B5+1")
    );
    Ok(())
}

#[test]
fn reference_leaving_sheet_errors() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(cell_at("S1", 1, 0)), paste(cell_at("S1", 0, 7))],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 7).as_deref(),
        Some("#REF!+#REF!")
    );
    Ok(())
}

/// `A1:A2` of `S1` copied to `A7`, then the empty cells `F6:G6` copied over `A1:B1`, which hold a value, a style and a
/// formatted text.
fn clip_book_with_empty_cells_pasted_over_cells() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 0), (1, 0))),
            paste(cell_at("S1", 6, 0)),
            copy(rect("S1", (5, 5), (5, 6))),
            paste(cell_at("S1", 0, 0)),
        ],
    )?;
    Ok(workbook)
}

#[test]
fn a_paste_replaces_the_cells_it_covers_with_the_empty_cells_that_it_holds() -> TestResult {
    let workbook = clip_book_with_empty_cells_pasted_over_cells()?;
    assert_eq!(held(&workbook, "S1", 0, 0), (Value::Empty, None));
    assert_eq!(held(&workbook, "S1", 0, 1), (Value::Empty, None));
    Ok(())
}

#[test]
fn a_paste_of_empty_cells_removes_the_styles_of_the_cells_it_covers() -> TestResult {
    let workbook = clip_book_with_empty_cells_pasted_over_cells()?;
    assert_eq!(styled(&workbook, "S1"), vec![(6, 0, 7)]);
    Ok(())
}

#[test]
fn a_paste_of_empty_cells_removes_the_rich_text_of_the_cells_it_covers() -> TestResult {
    let workbook = clip_book_with_empty_cells_pasted_over_cells()?;
    assert!(
        workbook
            .sheet("S1")
            .and_then(|view| view.rich_text(CellPos { row: 0, col: 1 }))
            .is_none()
    );
    Ok(())
}

#[test]
fn a_copy_pasted_before_empty_cells_keeps_its_formulas() -> TestResult {
    let workbook = clip_book_with_empty_cells_pasted_over_cells()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 7, 0).as_deref(),
        Some("A7+B7")
    );
    Ok(())
}

fn clip_book_with_a_cut() -> Result<(Workbook, Clipboard), Box<dyn std::error::Error>> {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 2)))],
    )?;
    Ok((workbook, clipboard))
}

/// The workbook of `clip_book` with `A1:C2` of `S1` cut and pasted at `A6`.
fn clip_book_with_a_cut_pasted() -> Result<Workbook, Box<dyn std::error::Error>> {
    let (mut workbook, clipboard) = clip_book_with_a_cut()?;
    run(&mut workbook, &clipboard, &[paste(cell_at("S1", 5, 0))])?;
    Ok(workbook)
}

#[test]
fn a_cut_empties_the_values_of_its_cells() -> TestResult {
    let (workbook, _) = clip_book_with_a_cut()?;
    assert_eq!(held(&workbook, "S1", 0, 0), (Value::Empty, None));
    assert_eq!(held(&workbook, "S1", 1, 0), (Value::Empty, None));
    Ok(())
}

#[test]
fn a_cut_removes_the_styles_of_its_cells() -> TestResult {
    let (workbook, _) = clip_book_with_a_cut()?;
    assert_eq!(styled(&workbook, "S1"), Vec::new());
    Ok(())
}

#[test]
fn a_cut_removes_the_rich_text_of_its_cells() -> TestResult {
    let (workbook, _) = clip_book_with_a_cut()?;
    assert!(
        workbook
            .sheet("S1")
            .and_then(|view| view.rich_text(CellPos { row: 0, col: 1 }))
            .is_none()
    );
    Ok(())
}

#[test]
fn what_reads_the_cells_of_a_cut_is_left_alone_until_the_paste() -> TestResult {
    let (workbook, _) = clip_book_with_a_cut()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A1+B1")
    );
    Ok(())
}

#[test]
fn what_reads_all_the_cells_of_a_cut_follows_them_to_the_paste() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A6+B6")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 4).as_deref(),
        Some("SUM(A6:B7)")
    );
    assert_eq!(clip_formula(&workbook, "S1", 3, 4).as_deref(), Some("C7"));
    assert_eq!(
        clip_formula(&workbook, "S2", 0, 1).as_deref(),
        Some("'S1'!A6+'S1'!C7")
    );
    Ok(())
}

#[test]
fn what_reads_some_of_the_cells_of_a_cut_or_other_cells_does_not_follow() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 2, 4).as_deref(),
        Some("SUM(A1:A9)")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 4, 4).as_deref(),
        Some("S2!A1+5")
    );
    Ok(())
}

#[test]
fn the_cells_of_a_cut_read_the_cells_that_moved() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 6, 0).as_deref(),
        Some("A6+B6")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 6, 1).as_deref(),
        Some("$A$6+B6")
    );
    Ok(())
}

#[test]
fn the_cells_of_a_cut_keep_the_references_outside() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 6, 2).as_deref(),
        Some("'S2'!A1+1")
    );
    Ok(())
}

#[test]
fn the_styles_of_a_cut_move_to_the_paste() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted()?;
    assert_eq!(styled(&workbook, "S1"), vec![(5, 0, 7)]);
    Ok(())
}

#[test]
fn a_name_that_reads_all_the_cells_of_a_cut_follows_them() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted()?;
    assert_eq!(
        name_expression(&workbook, "block").as_deref(),
        Some("'S1'!$A$6:$B$7")
    );
    Ok(())
}

#[test]
fn a_name_that_reads_some_of_the_cells_of_a_cut_stays() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted()?;
    assert_eq!(
        name_expression(&workbook, "part").as_deref(),
        Some("S1!$A$1:$D$1")
    );
    Ok(())
}

fn clip_book_with_a_cut_pasted_twice() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (1, 2))),
            paste(cell_at("S1", 5, 0)),
            paste(cell_at("S1", 11, 0)),
        ],
    )?;
    Ok(workbook)
}

#[test]
fn second_cut_paste_copies() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted_twice()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 12, 0).as_deref(),
        Some("A12+B12")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 12, 1).as_deref(),
        Some("$A$1+B12")
    );
    assert_eq!(held(&workbook, "S1", 11, 0), (Value::Number(1.0), None));
    Ok(())
}

#[test]
fn what_reads_a_cut_follows_it_at_the_first_paste_only() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted_twice()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A6+B6")
    );
    Ok(())
}

#[test]
fn cut_other_sheet_names_sheet() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted_in_the_other_sheet()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("'S2'!B5+'S2'!C5")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 4).as_deref(),
        Some("SUM('S2'!B5:C6)")
    );
    Ok(())
}

#[test]
fn the_cells_of_a_cut_pasted_in_another_sheet_read_from_there() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted_in_the_other_sheet()?;
    assert_eq!(
        clip_formula(&workbook, "S2", 5, 1).as_deref(),
        Some("B5+C5")
    );
    assert_eq!(
        clip_formula(&workbook, "S2", 5, 2).as_deref(),
        Some("$B$5+C5")
    );
    assert_eq!(
        clip_formula(&workbook, "S2", 5, 3).as_deref(),
        Some("'S2'!A1+1")
    );
    Ok(())
}

#[test]
fn the_styles_of_a_cut_pasted_in_another_sheet_go_with_it() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted_in_the_other_sheet()?;
    assert_eq!(styled(&workbook, "S2"), vec![(4, 1, 7)]);
    Ok(())
}

fn clip_book_with_a_cut_pasted_in_the_other_sheet() -> Result<Workbook, Box<dyn std::error::Error>>
{
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 2))), paste(cell_at("S2", 4, 1))],
    )?;
    Ok(workbook)
}

#[test]
fn cut_formula_other_sheet_keeps_reading() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(cell_at("S1", 0, 4)), paste(cell_at("S2", 6, 0))],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S2", 6, 0).as_deref(),
        Some("'S1'!A1+'S1'!B1")
    );
    Ok(())
}

#[test]
fn a_cut_onto_its_own_place_leaves_the_cells_and_their_readers() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 1))), paste(cell_at("S1", 0, 0))],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 0).as_deref(),
        Some("A1+B1")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A1+B1")
    );
    Ok(())
}

#[test]
fn a_cut_over_itself_moves_the_cells_and_their_readers() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 1))), paste(cell_at("S1", 1, 1))],
    )?;
    assert_eq!(held(&workbook, "S1", 0, 0), (Value::Empty, None));
    assert_eq!(held(&workbook, "S1", 1, 1), (Value::Number(1.0), None));
    assert_eq!(
        clip_formula(&workbook, "S1", 2, 1).as_deref(),
        Some("B2+C2")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 4).as_deref(),
        Some("SUM(B2:C3)")
    );
    Ok(())
}

/// `A1` of `clip_book` cut and pasted over `B1`.
fn clip_book_with_a_cell_cut_over_its_neighbour() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(cell_at("S1", 0, 0)), paste(cell_at("S1", 0, 1))],
    )?;
    Ok(workbook)
}

#[test]
fn a_cut_over_a_cell_replaces_its_value() -> TestResult {
    let workbook = clip_book_with_a_cell_cut_over_its_neighbour()?;
    assert_eq!(held(&workbook, "S1", 0, 1), (Value::Number(1.0), None));
    Ok(())
}

#[test]
fn a_formula_that_reads_a_cut_cell_and_an_overwritten_one_follows_the_cut_cell() -> TestResult {
    let workbook = clip_book_with_a_cell_cut_over_its_neighbour()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 0).as_deref(),
        Some("B1+B1")
    );
    Ok(())
}

#[test]
fn a_range_that_reads_a_cut_cell_and_others_stays() -> TestResult {
    let workbook = clip_book_with_a_cell_cut_over_its_neighbour()?;
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 4).as_deref(),
        Some("SUM(A1:B2)")
    );
    Ok(())
}

fn whole_row() -> sheetrs_ops::Reference {
    sheetrs_ops::RowsRef {
        sheet: "S1".to_owned(),
        first: 0,
        count: 1,
    }
    .into()
}

fn whole_column() -> sheetrs_ops::Reference {
    sheetrs_ops::ColumnsRef {
        sheet: "S1".to_owned(),
        first: 0,
        count: 1,
    }
    .into()
}

#[test]
fn a_paste_of_a_whole_row_takes_its_first_cell() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(whole_row()), paste(cell_at("S1", 9, 0))],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 9, 4).as_deref(),
        Some("A10+B10")
    );
    Ok(())
}

#[test]
fn a_paste_of_a_whole_row_away_from_the_first_column_is_refused() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(&mut workbook, &clipboard, &[copy(whole_row())])?;
    let refused = run(&mut workbook, &clipboard, &[paste(cell_at("S1", 12, 1))]);
    assert!(matches!(refused, Err(Error::PasteOutOfRange)));
    assert_eq!(held(&workbook, "S1", 12, 1), (Value::Empty, None));
    Ok(())
}

#[test]
fn a_paste_of_a_whole_column_takes_its_first_cell() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(whole_column()), paste(cell_at("S1", 0, 9))],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 9).as_deref(),
        Some("J1+K1")
    );
    Ok(())
}

#[test]
fn a_paste_of_a_whole_column_away_from_the_first_row_is_refused() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(&mut workbook, &clipboard, &[copy(whole_column())])?;
    let refused = run(&mut workbook, &clipboard, &[paste(cell_at("S1", 1, 12))]);
    assert!(matches!(refused, Err(Error::PasteOutOfRange)));
    Ok(())
}

#[test]
fn oversized_paste_refused() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    let before = workbook.fingerprint();
    let refused = run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (0, 0), (1, 2))),
            paste(cell_at("S1", sheetrs_core::MAX_ROWS - 1, 0)),
        ],
    );
    assert!(matches!(refused, Err(Error::PasteOutOfRange)));
    assert_eq!(workbook.fingerprint(), before);
    assert_eq!(
        held(&workbook, "S1", sheetrs_core::MAX_ROWS - 1, 0).0,
        Value::Empty
    );
    Ok(())
}

#[test]
fn empty_clipboard_pastes_nothing() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    assert!(clipboard.is_empty());
    run(&mut workbook, &clipboard, &[paste(cell_at("S1", 9, 9))])?;
    assert_eq!(held(&workbook, "S1", 9, 9), (Value::Empty, None));
    Ok(())
}

#[test]
fn a_copy_fills_the_clipboard() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(&mut workbook, &clipboard, &[copy(cell_at("S1", 0, 0))])?;
    assert!(!clipboard.is_empty());
    Ok(())
}

#[test]
fn a_copy_cut_or_paste_of_a_missing_sheet_is_refused_and_changes_nothing() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(&mut workbook, &clipboard, &[copy(cell_at("S1", 0, 0))])?;
    for operation in [
        copy(cell_at("Nope", 0, 0)),
        cut(cell_at("Nope", 0, 0)),
        paste(cell_at("Nope", 0, 0)),
    ] {
        let before = workbook.fingerprint();
        let refused = run(&mut workbook, &clipboard, &[operation]);
        assert_eq!(workbook.fingerprint(), before);
        assert!(
            matches!(&refused, Err(Error::NoSuchSheet(sheet)) if sheet == "Nope"),
            "{refused:?}"
        );
    }
    Ok(())
}

#[test]
fn a_cut_of_a_name_is_refused_and_changes_nothing() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    let name: sheetrs_ops::Reference = sheetrs_ops::NameRef {
        name: "block".to_owned(),
        sheet: None,
    }
    .into();
    let before = workbook.fingerprint();
    let refused = run(&mut workbook, &clipboard, &[cut(name)]);
    assert_eq!(workbook.fingerprint(), before);
    assert!(
        matches!(
            &refused,
            Err(Error::UnsupportedReference { kind: "name", .. })
        ),
        "{refused:?}"
    );
    Ok(())
}

#[test]
fn a_refused_operation_keeps_the_clipboard() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(&mut workbook, &clipboard, &[copy(cell_at("S1", 0, 0))])?;
    let _ = run(&mut workbook, &clipboard, &[cut(cell_at("Nope", 0, 0))]);
    run(&mut workbook, &clipboard, &[paste(cell_at("S1", 9, 9))])?;
    assert_eq!(held(&workbook, "S1", 9, 9).0, Value::Number(1.0));
    Ok(())
}

fn array_with_source_values() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.fill_array(
        CellPos { row: 0, col: 0 },
        CellPos { row: 1, col: 1 },
        "A5:A6*2",
    )?;
    for (row, col, value) in [(0, 6, 5.0), (1, 6, 6.0), (0, 7, 7.0), (1, 7, 8.0)] {
        builder.set(
            CellPos { row, col },
            &Cell {
                value: Value::Number(value),
                formula: None,
                stale: false,
            },
        )?;
    }
    builder.finish();
    Ok(workbook)
}

fn areas(workbook: &Workbook) -> Vec<((u32, u32), (u32, u32))> {
    workbook.sheet("S1").map_or_default(|view| {
        view.array_areas()
            .iter()
            .map(|(a, b)| ((a.row, a.col), (b.row, b.col)))
            .collect()
    })
}

#[test]
fn a_copy_of_an_array_pastes_the_whole_array() -> TestResult {
    let mut workbook = array_with_source_values()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(rect("S1", (0, 0), (1, 1))), paste(cell_at("S1", 0, 3))],
    )?;
    assert_eq!(areas(&workbook), vec![((0, 0), (1, 1)), ((0, 3), (1, 4))]);
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 3).as_deref(),
        Some("D5:D6*2")
    );
    Ok(())
}

#[test]
fn a_cut_of_an_array_pastes_the_whole_array() -> TestResult {
    let mut workbook = array_with_source_values()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 1))), paste(cell_at("S1", 3, 0))],
    )?;
    assert_eq!(areas(&workbook), vec![((3, 0), (4, 1))]);
    assert_eq!(
        clip_formula(&workbook, "S1", 3, 0).as_deref(),
        Some("A5:A6*2")
    );
    Ok(())
}

#[test]
fn a_copy_of_the_first_cell_of_an_array_takes_the_whole_array() -> TestResult {
    let mut workbook = array_with_source_values()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(rect("S1", (0, 0), (0, 0))), paste(cell_at("S1", 8, 0))],
    )?;
    assert_eq!(areas(&workbook).last().copied(), Some(((8, 0), (9, 1))));
    Ok(())
}

#[test]
fn a_copy_leaves_out_the_cells_of_an_array_whose_first_cell_it_does_not_hold() -> TestResult {
    let mut workbook = array_with_source_values()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (1, 0), (1, 1))),
            paste(cell_at("S1", 12, 0)),
        ],
    )?;
    assert_eq!(areas(&workbook).len(), 1);
    assert_eq!(held(&workbook, "S1", 12, 0), (Value::Empty, None));
    Ok(())
}

#[test]
fn a_cut_of_part_of_an_array_changes_nothing() -> TestResult {
    let mut workbook = array_with_source_values()?;
    let clipboard = Clipboard::new();
    let before = workbook.fingerprint();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (0, 0)))],
    )?;
    assert_eq!(workbook.fingerprint(), before);
    assert_eq!(areas(&workbook).len(), 1);
    Ok(())
}

#[test]
fn a_paste_over_part_of_an_array_changes_nothing() -> TestResult {
    let mut workbook = array_with_source_values()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(rect("S1", (0, 6), (1, 6)))],
    )?;
    let before = workbook.fingerprint();
    run(&mut workbook, &clipboard, &[paste(cell_at("S1", 0, 1))])?;
    assert_eq!(workbook.fingerprint(), before);
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 1).as_deref(),
        Some("A5:A6*2")
    );
    Ok(())
}

#[test]
fn a_paste_over_a_whole_array_replaces_it() -> TestResult {
    let mut workbook = array_with_source_values()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(rect("S1", (0, 6), (1, 7))), paste(cell_at("S1", 0, 0))],
    )?;
    assert_eq!(held(&workbook, "S1", 0, 1), (Value::Number(7.0), None));
    assert_eq!(areas(&workbook), Vec::new());
    Ok(())
}

#[test]
fn a_copy_of_a_member_of_a_shared_formula_pastes_its_expanded_formula() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S2", (19, 1), (19, 1))),
            paste(cell_at("S2", 30, 3)),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S2", 30, 3).as_deref(),
        Some("SUM('S1'!C31:C35)")
    );
    Ok(())
}

#[test]
fn a_cut_of_the_anchor_of_a_shared_formula_expands_the_group() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S2", (0, 1), (0, 1))), paste(cell_at("S2", 0, 5))],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S2", 0, 5).as_deref(),
        Some("SUM('S1'!A1:A5)")
    );
    assert!(!workbook.sheet("S2").ok_or("no sheet")?.has_shared_groups());
    assert_eq!(
        clip_formula(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A20:A24)")
    );
    Ok(())
}

#[test]
fn plan_calculates_paste_before_values() -> TestResult {
    let mut workbook = clip_book()?;
    let operations = [
        copy(rect("S1", (0, 0), (1, 1))),
        paste(cell_at("S1", 5, 0)),
        ops::to_values("S1", CellPos { row: 5, col: 0 }, CellPos { row: 6, col: 1 }),
    ];
    sheetrs_ops::execute(
        &mut workbook,
        &operations,
        sheetrs_calc::Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    assert_eq!(held(&workbook, "S1", 6, 0), (Value::Number(3.0), None));
    assert_eq!(held(&workbook, "S1", 6, 1), (Value::Number(3.0), None));
    Ok(())
}

fn define(workbook: &mut Workbook, name: &str, expression: &str) {
    workbook.define_name_replacing(sheetrs_core::NamedExpression {
        name: name.to_owned(),
        scope: None,
        expression: expression.to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
}

/// A workbook of one sheet, `S1`, that holds `cells`.
fn one_sheet(
    cells: &[(u32, u32, Value, Option<&str>)],
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let cells: Vec<_> = cells
        .iter()
        .map(|(row, col, value, formula)| (*row, *col, value.clone(), *formula, false))
        .collect();
    put(&mut workbook, &cells)?;
    Ok(workbook)
}

#[test]
fn clipboard_handles_share_contents() -> TestResult {
    let mut workbook = clip_book()?;
    let mut other = one_sheet(&[])?;
    let first = Clipboard::new();
    let second = first.clone();
    let own = Clipboard::new();
    run(&mut workbook, &first, &[copy(cell_at("S1", 0, 1))])?;
    assert!(!second.is_empty());
    assert!(own.is_empty());
    run(&mut other, &second, &[paste(cell_at("S1", 3, 3))])?;
    assert_eq!(held(&other, "S1", 3, 3).0, Value::Number(2.0));
    Ok(())
}

/// The workbook of `clip_book` with `A1:B2` of `S1` copied into a workbook that holds 500 in its `A1`.
fn copy_pasted_into_another_workbook() -> Result<(Workbook, Workbook), Box<dyn std::error::Error>> {
    let mut source = clip_book()?;
    let mut other = one_sheet(&[(0, 0, Value::Number(500.0), None)])?;
    let clipboard = Clipboard::new();
    run(&mut source, &clipboard, &[copy(rect("S1", (0, 0), (1, 1)))])?;
    run(&mut other, &clipboard, &[paste(cell_at("S1", 9, 0))])?;
    Ok((source, other))
}

#[test]
fn a_copy_pasted_into_another_workbook_rereads_its_references() -> TestResult {
    let (_, other) = copy_pasted_into_another_workbook()?;
    assert_eq!(held(&other, "S1", 9, 0), (Value::Number(1.0), None));
    assert_eq!(
        clip_formula(&other, "S1", 10, 0).as_deref(),
        Some("A10+B10")
    );
    // A reference to a cell of the block follows it, absolute or not.
    assert_eq!(
        clip_formula(&other, "S1", 10, 1).as_deref(),
        Some("$A$10+B10")
    );
    Ok(())
}

#[test]
fn a_copy_pasted_into_another_workbook_takes_the_formatted_text() -> TestResult {
    let (_, other) = copy_pasted_into_another_workbook()?;
    assert_eq!(
        other
            .sheet("S1")
            .and_then(|view| view.rich_text(CellPos { row: 9, col: 1 })),
        Some(("2", "<r>2</r>"))
    );
    Ok(())
}

#[test]
fn a_copy_pasted_into_another_workbook_leaves_the_style_behind() -> TestResult {
    // The other workbook does not number its styles as the source does.
    let (_, other) = copy_pasted_into_another_workbook()?;
    assert_eq!(styled(&other, "S1"), Vec::<(u32, u32, u32)>::new());
    Ok(())
}

#[test]
fn a_copy_pasted_into_another_workbook_leaves_its_other_cells() -> TestResult {
    let (_, other) = copy_pasted_into_another_workbook()?;
    assert_eq!(held(&other, "S1", 0, 0).0, Value::Number(500.0));
    Ok(())
}

#[test]
fn a_copy_pasted_into_another_workbook_leaves_the_source_as_it_was() -> TestResult {
    let (source, _) = copy_pasted_into_another_workbook()?;
    assert_eq!(styled(&source, "S1"), vec![(0, 0, 7)]);
    assert_eq!(
        clip_formula(&source, "S1", 1, 1).as_deref(),
        Some("$A$1+B1")
    );
    Ok(())
}

#[test]
fn block_sheet_name_becomes_paste_sheet() -> TestResult {
    let mut source = one_sheet(&[
        (0, 0, Value::Number(1.0), None),
        (0, 1, Value::Number(2.0), Some("S1!A1+1")),
        (0, 2, Value::Number(3.0), Some("SUM(S1!A1:B1)")),
    ])?;
    let mut other = Workbook::new();
    other.sheet_builder("Target").finish();
    let clipboard = Clipboard::new();
    run(&mut source, &clipboard, &[copy(rect("S1", (0, 0), (0, 2)))])?;
    run(&mut other, &clipboard, &[paste(cell_at("Target", 4, 1))])?;
    assert_eq!(
        clip_formula(&other, "Target", 4, 2).as_deref(),
        Some("Target!B5+1")
    );
    assert_eq!(
        clip_formula(&other, "Target", 4, 3).as_deref(),
        Some("SUM(Target!B5:C5)")
    );
    Ok(())
}

/// `A1:B2` of the `clip_book` cut and pasted into an empty workbook.
fn cut_pasted_into_another_workbook()
-> Result<(Workbook, Workbook, Clipboard), Box<dyn std::error::Error>> {
    let mut source = clip_book()?;
    let mut other = one_sheet(&[])?;
    let clipboard = Clipboard::new();
    run(&mut source, &clipboard, &[cut(rect("S1", (0, 0), (1, 1)))])?;
    run(&mut other, &clipboard, &[paste(cell_at("S1", 9, 0))])?;
    Ok((source, other, clipboard))
}

#[test]
fn a_cut_pasted_into_another_workbook_rereads_its_references() -> TestResult {
    let (_, other, _) = cut_pasted_into_another_workbook()?;
    assert_eq!(held(&other, "S1", 9, 1), (Value::Number(2.0), None));
    assert_eq!(
        clip_formula(&other, "S1", 10, 1).as_deref(),
        Some("$A$10+B10")
    );
    Ok(())
}

#[test]
fn a_cut_pasted_into_another_workbook_empties_the_source_and_leaves_what_reads_it() -> TestResult {
    let (source, _, _) = cut_pasted_into_another_workbook()?;
    assert_eq!(held(&source, "S1", 0, 0), (Value::Empty, None));
    assert_eq!(clip_formula(&source, "S1", 0, 4).as_deref(), Some("A1+B1"));
    assert_eq!(
        clip_formula(&source, "S1", 1, 4).as_deref(),
        Some("SUM(A1:B2)")
    );
    Ok(())
}

#[test]
fn a_paste_into_the_source_after_a_cut_pasted_elsewhere_is_a_copy() -> TestResult {
    let (mut source, _, clipboard) = cut_pasted_into_another_workbook()?;
    run(&mut source, &clipboard, &[paste(cell_at("S1", 19, 0))])?;
    assert_eq!(
        clip_formula(&source, "S1", 20, 1).as_deref(),
        Some("$A$1+B20")
    );
    assert_eq!(clip_formula(&source, "S1", 0, 4).as_deref(), Some("A1+B1"));
    Ok(())
}

#[test]
fn source_edit_after_copy_keeps_paste() -> TestResult {
    let mut source = clip_book()?;
    let mut other = one_sheet(&[])?;
    let clipboard = Clipboard::new();
    run(&mut source, &clipboard, &[copy(rect("S1", (0, 0), (1, 1)))])?;
    run(
        &mut source,
        &Clipboard::new(),
        &[ops::delete_rows("S1", 0..2), Operation::hide_sheet("S2")],
    )?;
    drop(source);
    run(&mut other, &clipboard, &[paste(cell_at("S1", 3, 3))])?;
    assert_eq!(held(&other, "S1", 3, 3), (Value::Number(1.0), None));
    assert_eq!(clip_formula(&other, "S1", 4, 4).as_deref(), Some("$D$4+E4"));
    Ok(())
}

/// A cut of `A1:C2` of `clip_book`, which reads `S2` from a cell of the block, and a workbook that is not the source.
fn cut_that_reads_another_sheet()
-> Result<(Workbook, Workbook, Clipboard), Box<dyn std::error::Error>> {
    let mut source = clip_book()?;
    let other = one_sheet(&[(0, 0, Value::Number(500.0), None)])?;
    let clipboard = Clipboard::new();
    run(&mut source, &clipboard, &[cut(rect("S1", (0, 0), (1, 2)))])?;
    Ok((source, other, clipboard))
}

#[test]
fn a_block_that_reads_another_sheet_is_refused_in_another_workbook_and_changes_nothing()
-> TestResult {
    let (_, mut other, clipboard) = cut_that_reads_another_sheet()?;
    let refused = run(&mut other, &clipboard, &[paste(cell_at("S1", 9, 0))]);
    assert!(matches!(refused, Err(Error::ExternalReference)));
    assert_eq!(held(&other, "S1", 9, 0), (Value::Empty, None));
    assert_eq!(held(&other, "S1", 0, 0), (Value::Number(500.0), None));
    Ok(())
}

#[test]
fn a_refused_paste_in_another_workbook_keeps_the_cut_for_the_workbook_it_came_from() -> TestResult {
    let (mut source, mut other, clipboard) = cut_that_reads_another_sheet()?;
    let _ = run(&mut other, &clipboard, &[paste(cell_at("S1", 9, 0))]);
    assert!(!clipboard.is_empty());
    run(&mut source, &clipboard, &[paste(cell_at("S1", 5, 0))])?;
    assert_eq!(clip_formula(&source, "S1", 0, 4).as_deref(), Some("A6+B6"));
    Ok(())
}

/// A copy of `B1` of a workbook that defines `total`, which `B1` reads.
fn copy_that_reads_a_name() -> Result<Clipboard, Box<dyn std::error::Error>> {
    let mut named = one_sheet(&[
        (0, 0, Value::Number(1.0), None),
        (0, 1, Value::Number(3.0), Some("total+1")),
    ])?;
    define(&mut named, "total", "S1!$A$1");
    let with_name = Clipboard::new();
    run(&mut named, &with_name, &[copy(rect("S1", (0, 1), (0, 1)))])?;
    Ok(with_name)
}

#[test]
fn a_name_that_the_other_workbook_defines_is_kept() -> TestResult {
    let with_name = copy_that_reads_a_name()?;
    let mut has = one_sheet(&[])?;
    define(&mut has, "total", "S1!$A$9");
    run(&mut has, &with_name, &[paste(cell_at("S1", 2, 0))])?;
    assert_eq!(clip_formula(&has, "S1", 2, 0).as_deref(), Some("total+1"));
    Ok(())
}

#[test]
fn a_name_that_the_other_workbook_lacks_is_refused() -> TestResult {
    let with_name = copy_that_reads_a_name()?;
    let mut lacks = one_sheet(&[])?;
    let refused = run(&mut lacks, &with_name, &[paste(cell_at("S1", 2, 0))]);
    assert!(matches!(refused, Err(Error::ExternalReference)));
    assert_eq!(held(&lacks, "S1", 2, 0), (Value::Empty, None));
    Ok(())
}

fn paste_into_new(clipboard: &Clipboard, index: u32) -> Result<Workbook, String> {
    let mut other = one_sheet(&[]).map_err(|error| error.to_string())?;
    run(&mut other, clipboard, &[paste(cell_at("S1", 5 * index, 0))])
        .map_err(|error| error.to_string())?;
    Ok(other)
}

#[test]
fn two_workbooks_share_clipboard() -> TestResult {
    let mut source = clip_book()?;
    let clipboard = Clipboard::new();
    run(&mut source, &clipboard, &[copy(rect("S1", (0, 0), (1, 1)))])?;
    // A target without threads pastes one after the other from the same clipboard.
    #[cfg(not(target_family = "wasm"))]
    let pasted = std::thread::scope(|scope| {
        let threads: Vec<_> = (1_u32..=2)
            .map(|index| {
                let clipboard = clipboard.clone();
                scope.spawn(move || paste_into_new(&clipboard, index))
            })
            .collect();
        threads
            .into_iter()
            .map(|thread| thread.join().map_err(|_| "a thread panicked".to_owned()))
            .collect::<Result<Vec<_>, _>>()
    })?;
    #[cfg(target_family = "wasm")]
    let pasted: Vec<_> = (1_u32..=2)
        .map(|index| paste_into_new(&clipboard, index))
        .collect();
    for (index, other) in (1_u32..).zip(pasted) {
        let other = other?;
        let row = 5 * index + 1;
        assert_eq!(
            clip_formula(&other, "S1", 5 * index + 1, 0),
            Some(format!("A{row}+B{row}"))
        );
    }
    Ok(())
}

/// The workbook, the clipboard and the readers of a cut that is followed by a move of a sheet.
type CutBeforeAMove = (Workbook, Clipboard, Vec<Option<String>>);

/// A cut of `A1:B2` of `clip_book`, then `S1` moved to the second place, and the readers of the cut before the paste.
fn cut_before_a_sheet_move() -> Result<CutBeforeAMove, Box<dyn std::error::Error>> {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (1, 1))),
            Operation::MoveSheet {
                sheet: "S1".to_owned(),
                position: 1,
            },
        ],
    )?;
    let readers = (0..6)
        .map(|row| clip_formula(&workbook, "S1", row, 4))
        .collect();
    Ok((workbook, clipboard, readers))
}

#[test]
fn a_cut_pasted_after_a_sheet_move_arrives_intact() -> TestResult {
    let (mut workbook, clipboard, _) = cut_before_a_sheet_move()?;
    run(&mut workbook, &clipboard, &[paste(cell_at("S1", 10, 0))])?;
    assert_eq!(held(&workbook, "S1", 10, 1), (Value::Number(2.0), None));
    assert_eq!(
        clip_formula(&workbook, "S1", 11, 0).as_deref(),
        Some("A11+B11")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 11, 1).as_deref(),
        Some("$A$11+B11")
    );
    Ok(())
}

#[test]
fn a_cut_pasted_after_a_sheet_move_leaves_what_reads_it() -> TestResult {
    let (mut workbook, clipboard, before) = cut_before_a_sheet_move()?;
    run(&mut workbook, &clipboard, &[paste(cell_at("S1", 10, 0))])?;
    let after: Vec<_> = (0..6)
        .map(|row| clip_formula(&workbook, "S1", row, 4))
        .collect();
    assert_eq!(before, after);
    Ok(())
}

/// `A1:C2` of `clip_book` (a style, a formatted text and a formula that reads another sheet) cut, a row inserted, and
/// the cut pasted in `S2`.
fn cut_pasted_in_another_sheet_after_an_insertion() -> Result<Workbook, Box<dyn std::error::Error>>
{
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (1, 2))),
            ops::insert_rows("S1", 0..1),
            paste(cell_at("S2", 10, 0)),
        ],
    )?;
    Ok(workbook)
}

#[test]
fn a_cut_keeps_the_sheet_that_a_formula_reads_after_an_insertion() -> TestResult {
    let workbook = cut_pasted_in_another_sheet_after_an_insertion()?;
    assert_eq!(
        clip_formula(&workbook, "S2", 11, 2).as_deref(),
        Some("'S2'!A1+1")
    );
    Ok(())
}

#[test]
fn a_cut_keeps_its_styles_after_an_insertion() -> TestResult {
    let workbook = cut_pasted_in_another_sheet_after_an_insertion()?;
    assert_eq!(styled(&workbook, "S2"), vec![(10, 0, 7)]);
    Ok(())
}

#[test]
fn a_cut_keeps_its_formatted_text_after_an_insertion() -> TestResult {
    let workbook = cut_pasted_in_another_sheet_after_an_insertion()?;
    assert_eq!(
        workbook
            .sheet("S2")
            .and_then(|view| view.rich_text(CellPos { row: 10, col: 1 })),
        Some(("2", "<r>2</r>"))
    );
    Ok(())
}

#[test]
fn cut_keeps_reading_outside_after_change() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(cell_at("S1", 0, 4)),
            ops::insert_rows("S1", 0..1),
            paste(cell_at("S1", 10, 6)),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 10, 6).as_deref(),
        Some("A1+B1")
    );
    Ok(())
}

#[test]
fn a_second_paste_of_a_cut_after_an_insertion_is_a_copy() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(cell_at("S1", 0, 4)),
            ops::insert_rows("S1", 0..1),
            paste(cell_at("S1", 10, 6)),
            paste(cell_at("S2", 10, 6)),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S2", 10, 6).as_deref(),
        Some("C11+D11")
    );
    Ok(())
}

#[test]
fn a_cut_pasted_in_another_sheet_after_an_insertion_names_the_sheet() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(cell_at("S1", 0, 4)),
            ops::insert_rows("S1", 0..1),
            paste(cell_at("S2", 10, 6)),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S2", 10, 6).as_deref(),
        Some("'S1'!A1+'S1'!B1")
    );
    Ok(())
}

/// A plan that cuts `A1:B2` of `clip_book`, runs `between` and pastes at `A11`.
fn plan_with_a_cut_and_a_paste_around(
    between: Operation,
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = clip_book()?;
    sheetrs_ops::execute(
        &mut workbook,
        &[
            cut(rect("S1", (0, 0), (1, 1))),
            between,
            paste(cell_at("S1", 10, 0)),
        ],
        sheetrs_calc::Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    Ok(workbook)
}

#[test]
fn plan_cut_follows_after_calculation() -> TestResult {
    let now = sheetrs_calc::Clock::Fixed(45_000.0);
    let workbook = plan_with_a_cut_and_a_paste_around(Operation::Calculate { now })?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A11+B11")
    );
    Ok(())
}

#[test]
fn plan_cut_follows_after_find() -> TestResult {
    let find = clear_of(vec![sheetrs_ops::Refs::find(
        rect("S1", (0, 0), (9, 9)),
        sheetrs_ops::Search {
            text: "zzz".to_owned(),
            matching: sheetrs_ops::Matching::Contains,
            case_sensitive: false,
            by_row: true,
            syntax: sheetrs_ops::Syntax::Text,
            look_in: sheetrs_ops::SearchIn::Values,
            filtered_rows: false,
        },
    )]);
    let workbook = plan_with_a_cut_and_a_paste_around(find)?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A11+B11")
    );
    Ok(())
}

#[test]
fn values_written_or_emptied_in_cells_without_a_formula_do_not_stop_a_cut_from_being_followed()
-> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 1)))],
    )?;
    run(
        &mut workbook,
        &Clipboard::new(),
        &[cut(cell_at("S1", 0, 2))],
    )?;
    run(
        &mut workbook,
        &Clipboard::new(),
        &[copy(cell_at("S1", 0, 2)), paste(cell_at("S1", 20, 20))],
    )?;
    run(&mut workbook, &clipboard, &[paste(cell_at("S1", 10, 0))])?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A11+B11")
    );
    Ok(())
}

#[test]
fn a_formula_that_becomes_a_value_stops_a_cut_from_being_followed() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 1)))],
    )?;
    run(
        &mut workbook,
        &Clipboard::new(),
        &[
            Operation::Calculate {
                now: sheetrs_calc::Clock::Fixed(45_000.0),
            },
            ops::to_values("S1", CellPos { row: 4, col: 4 }, CellPos { row: 4, col: 4 }),
        ],
    )?;
    run(&mut workbook, &clipboard, &[paste(cell_at("S1", 10, 0))])?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A1+B1")
    );
    Ok(())
}

#[test]
fn cut_left_workbook_still_follows() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 1)))],
    )?;
    run(&mut workbook, &clipboard, &[paste(cell_at("S1", 10, 0))])?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A11+B11")
    );
    Ok(())
}

#[test]
fn unknown_sheet_errors_other_workbook() -> TestResult {
    let mut source = one_sheet(&[
        (0, 0, Value::Number(1.0), None),
        (0, 1, Value::Number(2.0), Some("Gone!A1+A1")),
    ])?;
    let mut other = Workbook::new();
    other.sheet_builder("S1").finish();
    other.sheet_builder("Gone").finish();
    let clipboard = Clipboard::new();
    run(&mut source, &clipboard, &[copy(rect("S1", (0, 0), (0, 1)))])?;
    run(&mut other, &clipboard, &[paste(cell_at("S1", 9, 0))])?;
    assert_eq!(
        clip_formula(&other, "S1", 9, 1).as_deref(),
        Some("#REF!+A10")
    );
    Ok(())
}

#[test]
fn sheet_names_compare_ignoring_case() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(cell_at("s1", 0, 1)), paste(cell_at("S2", 3, 3))],
    )?;
    assert_eq!(held(&workbook, "S2", 3, 3).0, Value::Number(2.0));
    Ok(())
}

type Cells<'a> = &'a [(u32, u32, Value, Option<&'a str>, bool)];

/// A workbook whose sheets are given by name with their cells.
fn book(sheets: &[(&str, Cells<'_>)]) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    for (name, cells) in sheets {
        let mut builder = workbook.sheet_builder(*name);
        for (row, col, value, formula, stale) in *cells {
            builder.set(
                CellPos {
                    row: *row,
                    col: *col,
                },
                &Cell {
                    value: value.clone(),
                    formula: formula.map(|text| Formula::Text(text.to_owned())),
                    stale: *stale,
                },
            )?;
        }
        builder.finish();
    }
    Ok(workbook)
}

fn rename_sheet(sheet: &str, name: &str) -> Operation {
    Operation::RenameSheet {
        sheet: sheet.to_owned(),
        name: name.to_owned(),
    }
}

fn rename_name(name: &str, sheet: Option<&str>, new_name: &str) -> Operation {
    Operation::RenameName {
        target: sheetrs_ops::NameRef {
            name: name.to_owned(),
            sheet: sheet.map(str::to_owned),
        },
        new_name: new_name.to_owned(),
    }
}

fn stale_of(workbook: &Workbook, sheet: &str, row: u32, col: u32) -> Option<bool> {
    workbook
        .sheet(sheet)?
        .get(CellPos { row, col })
        .map(|cell| cell.to_cell().stale)
}

fn expression_of(workbook: &Workbook, name: &str, scope: Option<usize>) -> Option<String> {
    workbook
        .names()
        .iter()
        .find(|found| found.name == name && found.scope == scope)
        .map(|found| found.expression.clone())
}

fn cell_in(
    workbook: &Workbook,
    sheet: &str,
    row: u32,
    col: u32,
) -> Result<Cell, Box<dyn std::error::Error>> {
    Ok(workbook
        .sheet(sheet)
        .and_then(|view| view.get(CellPos { row, col }))
        .map(|view| view.to_cell())
        .ok_or("no cell")?)
}

/// `S2` and `S3` read `S1` in several ways, and three names read it too.
fn workbook_of_readers_of_a_sheet_to_rename() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(&[
        ("S1", &[(0, 0, Value::Number(1.0), None, false)]),
        (
            "S2",
            &[
                (0, 0, Value::Number(2.0), Some("S1!A1+1"), false),
                (0, 1, Value::Number(3.0), Some("SUM('S1'!A1:B3)"), false),
                (0, 2, Value::Number(4.0), Some("SUM(S1:S3!A1)"), false),
                (0, 3, Value::Number(5.0), Some("s1!A1"), false),
                (0, 4, Value::Number(6.0), Some("INDIRECT(\"S1!A1\")"), false),
                (0, 5, Value::Number(7.0), Some("S3!A1+S1!A1"), false),
            ],
        ),
        (
            "S3",
            &[(0, 0, Value::Number(1.0), Some("S2!A1*S1!A1"), false)],
        ),
    ])?;
    named(&mut workbook, "G", None, "S1!$A$1:$A$3");
    named(&mut workbook, "L", Some(0), "S1!$B$1");
    named(&mut workbook, "M", Some(1), "S1!$C$1+S3!$A$1");
    Ok(workbook)
}

#[test]
fn renaming_a_sheet_changes_its_name_in_place() -> TestResult {
    let mut workbook = workbook_of_readers_of_a_sheet_to_rename()?;
    apply(&mut workbook, &rename_sheet("S1", "My Sheet"))?;
    assert_eq!(sheet_names(&workbook), ["My Sheet", "S2", "S3"]);
    Ok(())
}

#[test]
fn renaming_a_sheet_rewrites_the_references_to_it() -> TestResult {
    let mut workbook = workbook_of_readers_of_a_sheet_to_rename()?;
    apply(&mut workbook, &rename_sheet("S1", "My Sheet"))?;
    let read = |sheet: &str, col: u32| formula_text(&workbook, sheet, 0, col);
    assert_eq!(read("S2", 0).as_deref(), Some("'My Sheet'!A1+1"));
    assert_eq!(read("S2", 1).as_deref(), Some("SUM('My Sheet'!A1:B3)"));
    assert_eq!(read("S2", 2).as_deref(), Some("SUM('My Sheet:S3'!A1)"));
    assert_eq!(read("S2", 3).as_deref(), Some("'My Sheet'!A1"));
    assert_eq!(read("S2", 5).as_deref(), Some("'S3'!A1+'My Sheet'!A1"));
    assert_eq!(read("S3", 0).as_deref(), Some("'S2'!A1*'My Sheet'!A1"));
    Ok(())
}

#[test]
fn renaming_a_sheet_leaves_the_text_of_indirect() -> TestResult {
    let mut workbook = workbook_of_readers_of_a_sheet_to_rename()?;
    apply(&mut workbook, &rename_sheet("S1", "My Sheet"))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 4).as_deref(),
        Some("INDIRECT(\"S1!A1\")")
    );
    Ok(())
}

#[test]
fn renaming_a_sheet_rewrites_the_names_that_read_it() -> TestResult {
    let mut workbook = workbook_of_readers_of_a_sheet_to_rename()?;
    apply(&mut workbook, &rename_sheet("S1", "My Sheet"))?;
    assert_eq!(
        expression_of(&workbook, "G", None).as_deref(),
        Some("'My Sheet'!$A$1:$A$3")
    );
    assert_eq!(
        expression_of(&workbook, "M", Some(1)).as_deref(),
        Some("'My Sheet'!$C$1+'S3'!$A$1")
    );
    Ok(())
}

#[test]
fn a_name_of_a_renamed_sheet_keeps_its_sheet() -> TestResult {
    let mut workbook = workbook_of_readers_of_a_sheet_to_rename()?;
    apply(&mut workbook, &rename_sheet("S1", "My Sheet"))?;
    assert_eq!(
        expression_of(&workbook, "L", Some(0)).as_deref(),
        Some("'My Sheet'!$B$1")
    );
    Ok(())
}

#[test]
fn an_apostrophe_in_a_sheet_name_is_quoted_by_doubling_it() -> TestResult {
    let mut workbook = workbook_of_readers_of_a_sheet_to_rename()?;
    apply(&mut workbook, &rename_sheet("S1", "O'Brien"))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("'O''Brien'!A1+1")
    );
    Ok(())
}

#[test]
fn a_range_of_sheets_quotes_an_apostrophe_too() -> TestResult {
    let mut workbook = workbook_of_readers_of_a_sheet_to_rename()?;
    apply(&mut workbook, &rename_sheet("S1", "O'Brien"))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 2).as_deref(),
        Some("SUM('O''Brien:S3'!A1)")
    );
    Ok(())
}

#[test]
fn a_sheet_name_that_needs_no_quotes_has_none() -> TestResult {
    let mut workbook = workbook_of_readers_of_a_sheet_to_rename()?;
    apply(&mut workbook, &rename_sheet("S1", "Plain"))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("Plain!A1+1")
    );
    Ok(())
}

fn workbook_with_stale_and_calculated_readers() -> Result<Workbook, Box<dyn std::error::Error>> {
    book(&[
        ("S1", &[(0, 0, Value::Number(1.0), None, false)]),
        (
            "S2",
            &[
                (0, 0, Value::Number(9.0), Some("S1!A1"), false),
                (0, 1, Value::Number(8.0), Some("S1!A1+1"), true),
                (0, 2, Value::Number(7.0), Some("1+1"), false),
            ],
        ),
    ])
}

#[test]
fn renaming_a_sheet_keeps_the_marks_of_the_formulas() -> TestResult {
    let mut workbook = workbook_with_stale_and_calculated_readers()?;
    apply(&mut workbook, &rename_sheet("S1", "R"))?;
    assert_eq!(stale_of(&workbook, "S2", 0, 0), Some(false));
    assert_eq!(stale_of(&workbook, "S2", 0, 1), Some(true));
    assert_eq!(stale_of(&workbook, "S2", 0, 2), Some(false));
    Ok(())
}

#[test]
fn renaming_a_sheet_keeps_the_cached_results() -> TestResult {
    let mut workbook = workbook_with_stale_and_calculated_readers()?;
    apply(&mut workbook, &rename_sheet("S1", "R"))?;
    assert_eq!(cell_in(&workbook, "S2", 0, 0)?.value, Value::Number(9.0));
    Ok(())
}

const SHEET_NAME_OBSERVATIONS: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/sheet_name_observations.tsv"
));

/// The `match` and `rename` lines of the observations of names: (kind, name, other, the office said yes).
fn name_probes() -> Vec<(&'static str, &'static str, &'static str, bool)> {
    SHEET_NAME_OBSERVATIONS
        .lines()
        .filter_map(|line| match line.split('\t').collect::<Vec<_>>()[..] {
            [kind @ ("match" | "rename"), name, other, found] => {
                Some((kind, name, other, found == "yes"))
            }
            _ => None,
        })
        .collect()
}

/// A sheet is found by the name that the office takes for its own.
#[test]
fn a_sheet_is_found_as_the_office_finds_it() {
    for (kind, name, other, yes) in name_probes() {
        if kind != "match" {
            continue;
        }
        let mut workbook = Workbook::new();
        workbook.sheet_builder(name).finish();
        let result = apply(&mut workbook, &rename_sheet(other, "Zz"));
        assert_eq!(
            result.is_ok(),
            yes,
            "{name:?} found by {other:?}: {result:?}"
        );
        if !yes {
            assert!(matches!(result, Err(Error::NoSuchSheet(_))), "{result:?}");
        }
    }
}

/// A second sheet cannot take the name that the office takes for the one that is there.
#[test]
fn a_second_sheet_cannot_take_a_name_that_the_office_takes_for_the_first() {
    for (kind, name, other, yes) in name_probes() {
        if kind != "rename" {
            continue;
        }
        let mut workbook = Workbook::new();
        workbook.sheet_builder(name).finish();
        workbook.sheet_builder("Second").finish();
        let result = apply(&mut workbook, &rename_sheet("Second", other));
        assert!(result.is_ok(), "{name:?} taken by {other:?}: {result:?}");
        let second = workbook.sheets().nth(1).map(|view| view.name().to_owned());
        let expected = if yes { other } else { "Second" };
        assert_eq!(
            second.as_deref(),
            Some(expected),
            "{name:?} taken by {other:?}"
        );
    }
}

fn workbook_with_the_name(name: &str) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    workbook.define_name(name_of(name, None));
    Ok(workbook)
}

/// A defined name is found, to rename, by the name that the office takes for its own.
#[test]
fn a_defined_name_is_found_to_rename_as_the_office_finds_it() -> TestResult {
    for (kind, name, other, yes) in name_probes() {
        if kind != "match" {
            continue;
        }
        let mut workbook = workbook_with_the_name(name)?;
        let renamed = apply(&mut workbook, &rename_name(other, None, "Zz"));
        assert_eq!(
            renamed.is_ok(),
            yes,
            "{name:?} found by {other:?}: {renamed:?}"
        );
    }
    Ok(())
}

/// A defined name is found, to delete, by the name that the office takes for its own.
#[test]
fn a_defined_name_is_found_to_delete_as_the_office_finds_it() -> TestResult {
    for (kind, name, other, yes) in name_probes() {
        if kind != "match" {
            continue;
        }
        let mut workbook = workbook_with_the_name(name)?;
        let deleted = apply(
            &mut workbook,
            &Operation::delete_name(sheetrs_ops::NameRef {
                name: other.to_owned(),
                sheet: None,
            }),
        );
        assert_eq!(
            deleted.is_ok(),
            yes,
            "{name:?} found by {other:?}: {deleted:?}"
        );
    }
    Ok(())
}

/// A second defined name takes the place of the one whose name the office takes for the new one.
#[test]
fn a_second_defined_name_replaces_the_one_that_the_office_takes_for_its_new_name() -> TestResult {
    for (kind, name, other, yes) in name_probes() {
        if kind != "rename" {
            continue;
        }
        let mut workbook = workbook_with_the_name(name)?;
        workbook.define_name(name_of("Second", None));
        let result = apply(&mut workbook, &rename_name("Second", None, other));
        assert!(result.is_ok(), "{name:?} taken by {other:?}: {result:?}");
        let left = if yes { 2 } else { 1 };
        assert_eq!(workbook.names().len(), left, "{name:?} taken by {other:?}");
    }
    Ok(())
}

fn workbook_of_two_sheets_one_reading_the_other() -> Result<Workbook, Box<dyn std::error::Error>> {
    book(&[
        ("S1", &[(0, 0, Value::Number(1.0), None, false)]),
        ("S2", &[(0, 0, Value::Number(2.0), Some("S1!A1"), false)]),
    ])
}

#[test]
fn a_sheet_renamed_as_one_that_exists_stays_as_it_was() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    let before = workbook.fingerprint();
    for name in ["s2", "S2"] {
        apply(&mut workbook, &rename_sheet("S1", name))?;
        assert_eq!(workbook.fingerprint(), before, "{name:?}");
    }
    Ok(())
}

#[test]
fn a_sheet_renamed_with_an_invalid_name_stays_as_it_was() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    let before = workbook.fingerprint();
    for name in [
        "", "a/b", "a[b", "a]b", "a:b", "a?b", "a*b", "a\\b", "'q", "q'",
    ] {
        apply(&mut workbook, &rename_sheet("S1", name))?;
        assert_eq!(workbook.fingerprint(), before, "{name:?}");
    }
    Ok(())
}

#[test]
fn a_missing_sheet_cannot_be_renamed() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    let result = apply(&mut workbook, &rename_sheet("Missing", "Z"));
    assert!(matches!(result, Err(Error::NoSuchSheet(_))));
    Ok(())
}

#[test]
fn a_refused_sheet_rename_changes_nothing() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    let before = workbook.fingerprint();
    for (sheet, name) in [("S1", "s2"), ("S1", "a/b"), ("S1", ""), ("Missing", "Z")] {
        let _ = apply(&mut workbook, &rename_sheet(sheet, name));
    }
    assert_eq!(workbook.fingerprint(), before);
    Ok(())
}

#[test]
fn a_sheet_renamed_as_itself_changes_nothing() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    let before = workbook.fingerprint();
    apply(&mut workbook, &rename_sheet("S1", "S1"))?;
    assert_eq!(workbook.fingerprint(), before);
    Ok(())
}

#[test]
fn a_sheet_renamed_with_a_change_of_case_is_renamed() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    apply(&mut workbook, &rename_sheet("S1", "s1"))?;
    assert_eq!(sheet_names(&workbook), ["s1", "S2"]);
    Ok(())
}

#[test]
fn the_formulas_that_read_a_sheet_renamed_with_a_change_of_case_are_rewritten() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    apply(&mut workbook, &rename_sheet("S1", "s1"))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("'s1'!A1")
    );
    Ok(())
}

#[test]
fn a_sheet_may_be_renamed_with_an_apostrophe_inside_or_forty_characters() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    apply(&mut workbook, &rename_sheet("S1", "O'Brien"))?;
    apply(&mut workbook, &rename_sheet("O'Brien", &"x".repeat(40)))?;
    Ok(())
}

#[test]
fn renaming_sheet_writes_out_shared() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    apply(&mut workbook, &rename_sheet("S1", "R"))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 1).as_deref(),
        Some("SUM(R!A1:A5)")
    );
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM(R!A20:A24)")
    );
    Ok(())
}

/// Gives the sheet at `index` an automatic filter over `A1:B3`.
fn add_filter(workbook: &mut Workbook, index: usize) -> Result<(), Box<dyn std::error::Error>> {
    workbook.edit_sheet_opaque(index, |opaque| {
        let tail = String::from_utf8_lossy(&opaque.frame.tail).replacen(
            "</worksheet>",
            r#"<autoFilter ref="A1:B3"/></worksheet>"#,
            1,
        );
        opaque.frame.tail = tail.into_bytes();
    })?;
    Ok(())
}

/// The names of the automatic filters in the workbook part that `workbook` is written with.
fn written_filter_names(workbook: &Workbook) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut bytes)?;
    let mut archive = zip::ZipArchive::new(bytes)?;
    let mut part = String::new();
    std::io::Read::read_to_string(&mut archive.by_name("xl/workbook.xml")?, &mut part)?;
    Ok(part
        .split("<definedName ")
        .filter(|element| element.starts_with(r#"name="_xlnm._FilterDatabase""#))
        .filter_map(|element| element.split("</definedName>").next())
        .map(str::to_owned)
        .collect())
}

/// `S2` reads `S1` from the XML that the model keeps whole: a conditional format, a validation and a
/// hyperlink, and `S1` has an automatic filter; then `S1` is renamed `New 1`.
fn workbook_with_a_renamed_sheet_in_package_xml() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(&[
        ("S1", &[(0, 0, Value::Number(1.0), None, false)]),
        ("S2", &[(0, 0, Value::Number(1.0), Some("S1!A1"), false)]),
    ])?;
    workbook = through_xlsx(&workbook)?;
    workbook.edit_sheet_opaque(1, |opaque| {
        opaque.frame.tail.extend_from_slice(
            br#"<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>S1!$A$1&gt;0</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>S1!$A$1:$A$3</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="C1" location="S1!A1"/></hyperlinks>"#,
        );
    })?;
    add_filter(&mut workbook, 0)?;
    apply(&mut workbook, &rename_sheet("S1", "New 1"))?;
    Ok(workbook)
}

fn tail_of_s2(workbook: &Workbook) -> Result<String, Box<dyn std::error::Error>> {
    Ok(workbook
        .sheet("S2")
        .and_then(|view| view.opaque())
        .map(|opaque| String::from_utf8_lossy(&opaque.frame.tail).into_owned())
        .ok_or("no part")?)
}

#[test]
fn renaming_a_sheet_rewrites_the_conditional_formats_of_the_package() -> TestResult {
    let workbook = workbook_with_a_renamed_sheet_in_package_xml()?;
    let tail = tail_of_s2(&workbook)?;
    assert!(
        tail.contains("<formula>'New 1'!$A$1&gt;0</formula>"),
        "{tail}"
    );
    Ok(())
}

#[test]
fn renaming_a_sheet_rewrites_the_validations_of_the_package() -> TestResult {
    let workbook = workbook_with_a_renamed_sheet_in_package_xml()?;
    let tail = tail_of_s2(&workbook)?;
    assert!(tail.contains("<formula1>'New 1'!$A$1:$A$3</formula1>"));
    Ok(())
}

#[test]
fn renaming_a_sheet_leaves_the_location_of_a_hyperlink() -> TestResult {
    let workbook = workbook_with_a_renamed_sheet_in_package_xml()?;
    let tail = tail_of_s2(&workbook)?;
    assert!(
        tail.contains(r#"location="S1!A1""#),
        "the location of a hyperlink is text that is not rewritten"
    );
    Ok(())
}

#[test]
fn renaming_a_sheet_renames_the_range_of_its_filter() -> TestResult {
    let workbook = workbook_with_a_renamed_sheet_in_package_xml()?;
    assert_eq!(
        written_filter_names(&workbook)?,
        [r#"name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">&apos;New 1&apos;!$A$1:$B$3"#]
    );
    Ok(())
}

#[test]
fn a_renamed_sheet_has_its_new_name_in_the_written_list_of_sheets() -> TestResult {
    let workbook = workbook_with_a_renamed_sheet_in_package_xml()?;
    let read = through_xlsx(&workbook)?;
    assert_eq!(sheet_names(&read), ["New 1", "S2"]);
    Ok(())
}

#[test]
fn a_renamed_sheet_has_its_new_name_in_the_written_cells() -> TestResult {
    let workbook = workbook_with_a_renamed_sheet_in_package_xml()?;
    let read = through_xlsx(&workbook)?;
    assert_eq!(
        formula_text(&read, "S2", 0, 0).as_deref(),
        Some("'New 1'!A1")
    );
    Ok(())
}

/// `clip_book` through XLSX with a conditional format and a validation that read `S1!A1:B2` in both sheets, and
/// `A1:B2` of `S1` cut and pasted at `A11`.
fn workbook_with_a_cut_that_the_package_xml_reads() -> Result<Workbook, Box<dyn std::error::Error>>
{
    let mut workbook = through_xlsx(&clip_book()?)?;
    for sheet in [0, 1] {
        workbook.edit_sheet_opaque(sheet, |opaque| {
            opaque.frame.tail.extend_from_slice(
                br#"<conditionalFormatting sqref="H1"><cfRule type="expression" priority="1"><formula>S1!$A$1&gt;B2</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="H2"><formula1>S1!$A$1:$B$2</formula1></dataValidation></dataValidations>"#,
            );
        })?;
    }
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 1))), paste(cell_at("S1", 10, 0))],
    )?;
    Ok(workbook)
}

fn opaque_tail(workbook: &Workbook, sheet: &str) -> Result<String, Box<dyn std::error::Error>> {
    Ok(workbook
        .sheet(sheet)
        .and_then(|view| view.opaque())
        .map(|opaque| String::from_utf8_lossy(&opaque.frame.tail).into_owned())
        .ok_or("no part")?)
}

#[test]
fn a_cut_moves_the_references_of_the_package_xml_of_its_sheet() -> TestResult {
    let workbook = workbook_with_a_cut_that_the_package_xml_reads()?;
    let first = opaque_tail(&workbook, "S1")?;
    assert!(
        first.contains("<formula>'S1'!$A$11&gt;B12</formula>"),
        "{first}"
    );
    assert!(
        first.contains("<formula1>'S1'!$A$11:$B$12</formula1>"),
        "{first}"
    );
    Ok(())
}

#[test]
fn a_cut_moves_the_references_of_the_package_xml_of_another_sheet() -> TestResult {
    let workbook = workbook_with_a_cut_that_the_package_xml_reads()?;
    let second = opaque_tail(&workbook, "S2")?;
    assert!(
        second.contains("<formula>'S1'!$A$11&gt;B2</formula>"),
        "a reference without sheet in another sheet reads that sheet: {second}"
    );
    assert!(
        second.contains("<formula1>'S1'!$A$11:$B$12</formula1>"),
        "{second}"
    );
    Ok(())
}

/// `A1:B2` of `S1` in `clip_book` cut, both sheets renamed and the cut pasted at `A11` of the renamed `S1`.
fn clip_book_with_a_cut_pasted_after_the_sheets_are_renamed()
-> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (1, 1))),
            rename_sheet("S2", "R2"),
            rename_sheet("S1", "R1"),
            paste(cell_at("R1", 10, 0)),
        ],
    )?;
    Ok(workbook)
}

#[test]
fn the_formulas_that_read_a_cut_follow_it_after_the_sheets_are_renamed() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted_after_the_sheets_are_renamed()?;
    assert_eq!(
        clip_formula(&workbook, "R1", 0, 4).as_deref(),
        Some("A11+B11")
    );
    Ok(())
}

#[test]
fn a_formula_of_another_sheet_follows_a_cut_and_names_the_renamed_sheet() -> TestResult {
    let workbook = clip_book_with_a_cut_pasted_after_the_sheets_are_renamed()?;
    assert_eq!(
        clip_formula(&workbook, "R2", 0, 1).as_deref(),
        Some("'R1'!A11+'R1'!C2")
    );
    Ok(())
}

#[test]
fn a_copy_that_read_a_sheet_reads_it_by_the_name_it_has_when_it_is_pasted() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (1, 2), (1, 2))),
            rename_sheet("S2", "R2"),
            paste(cell_at("S1", 6, 6)),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 6, 6).as_deref(),
        Some("'R2'!E6+1")
    );
    Ok(())
}

/// `S1` and `S2` with formulas that read the name `G`, a name `GN` that reads `G`, and formulas that read no name; the
/// name `g` is renamed `H`.
fn workbook_with_a_renamed_name() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(&[
        (
            "S1",
            &[
                (0, 0, Value::Number(1.0), None, false),
                (0, 1, Value::Number(1.0), Some("G"), false),
                (0, 2, Value::Number(2.0), Some("GN*2"), false),
                (0, 3, Value::Number(3.0), Some("1+2"), false),
                (0, 4, Value::Number(4.0), Some("A1+1"), false),
            ],
        ),
        ("S2", &[(0, 0, Value::Number(1.0), Some("g+1"), false)]),
    ])?;
    named(&mut workbook, "G", None, "S1!$A$1");
    named(&mut workbook, "GN", None, "G+1");
    apply(&mut workbook, &rename_name("g", None, "H"))?;
    Ok(workbook)
}

#[test]
fn a_renamed_name_keeps_its_place() -> TestResult {
    let workbook = workbook_with_a_renamed_name()?;
    assert_eq!(workbook.names()[0].name, "H");
    Ok(())
}

#[test]
fn renaming_a_name_rewrites_the_names_that_read_it() -> TestResult {
    let workbook = workbook_with_a_renamed_name()?;
    assert_eq!(workbook.names()[1].expression, "H+1");
    Ok(())
}

#[test]
fn renaming_a_name_leaves_the_text_of_the_formulas_of_the_cells() -> TestResult {
    let workbook = workbook_with_a_renamed_name()?;
    assert_eq!(formula_text(&workbook, "S1", 0, 1).as_deref(), Some("G"));
    assert_eq!(formula_text(&workbook, "S2", 0, 0).as_deref(), Some("g+1"));
    Ok(())
}

#[test]
fn renaming_a_name_calculates_again_the_formulas_that_read_a_defined_name() -> TestResult {
    let workbook = workbook_with_a_renamed_name()?;
    assert_eq!(stale_of(&workbook, "S1", 0, 1), Some(true));
    assert_eq!(stale_of(&workbook, "S1", 0, 2), Some(true));
    assert_eq!(stale_of(&workbook, "S2", 0, 0), Some(true));
    Ok(())
}

#[test]
fn renaming_a_name_leaves_the_formulas_that_read_no_name() -> TestResult {
    let workbook = workbook_with_a_renamed_name()?;
    assert_eq!(stale_of(&workbook, "S1", 0, 3), Some(false));
    assert_eq!(stale_of(&workbook, "S1", 0, 4), Some(false));
    Ok(())
}

const CALCULATE_STALE: sheetrs_calc::Options = sheetrs_calc::Options {
    now: sheetrs_calc::Clock::Fixed(45_000.0),
    all: false,
};

#[test]
fn a_formula_that_read_the_old_name_reads_a_name_that_is_not_defined() -> TestResult {
    let mut workbook = workbook_with_a_renamed_name()?;
    sheetrs_calc::recalculate(&mut workbook, CALCULATE_STALE)?;
    assert_eq!(
        cell_in(&workbook, "S1", 0, 1)?.value,
        Value::Error(ErrorKind::Name)
    );
    Ok(())
}

#[test]
fn a_formula_that_reads_a_name_that_read_the_renamed_one_is_calculated_with_the_new_name()
-> TestResult {
    let mut workbook = workbook_with_a_renamed_name()?;
    sheetrs_calc::recalculate(&mut workbook, CALCULATE_STALE)?;
    assert_eq!(cell_in(&workbook, "S1", 0, 2)?.value, Value::Number(4.0));
    Ok(())
}

#[test]
fn a_name_that_the_formulas_used_is_read_again_when_it_is_defined_again() -> TestResult {
    let mut workbook = workbook_with_a_renamed_name()?;
    sheetrs_calc::recalculate(&mut workbook, CALCULATE_STALE)?;
    named(&mut workbook, "G", None, "S1!$A$1+10");
    workbook.mark_formulas_stale();
    sheetrs_calc::recalculate(&mut workbook, CALCULATE_STALE)?;
    assert_eq!(cell_in(&workbook, "S1", 0, 1)?.value, Value::Number(11.0));
    Ok(())
}

/// Names `L` of the workbook and of `S1`, and the names `LLX`, `LG`, `LTX` and `LH` that read `L` from `S1`, the
/// workbook, `S2` and `S3`.
fn workbook_of_names_that_read_names() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(&[("S1", &[]), ("S2", &[]), ("S3", &[])])?;
    named(&mut workbook, "L", None, "S1!$C$1");
    named(&mut workbook, "L", Some(0), "S1!$B$1");
    named(&mut workbook, "LLX", Some(0), "L*2");
    named(&mut workbook, "LG", None, "L*3");
    named(&mut workbook, "LTX", Some(1), "L*4");
    named(&mut workbook, "LH", Some(2), "L*5");
    Ok(workbook)
}

fn expressions_of_the_readers_of_l(workbook: &Workbook) -> [String; 4] {
    ["LLX", "LG", "LTX", "LH"].map(|name| {
        workbook
            .names()
            .iter()
            .find(|found| found.name == name)
            .map_or_default(|found| found.expression.clone())
    })
}

#[test]
fn renaming_a_name_of_a_sheet_rewrites_the_names_that_read_it() -> TestResult {
    let mut workbook = workbook_of_names_that_read_names()?;
    apply(&mut workbook, &rename_name("L", Some("S1"), "K"))?;
    assert_eq!(
        expressions_of_the_readers_of_l(&workbook),
        ["K*2", "K*3", "L*4", "L*5"]
    );
    Ok(())
}

#[test]
fn a_name_of_the_workbook_reads_the_names_of_the_sheet_of_its_base_cell() -> TestResult {
    let mut workbook = workbook_of_names_that_read_names()?;
    named(&mut workbook, "L", Some(1), "S1!$B$1");
    let mut based = workbook
        .names()
        .iter()
        .find(|name| name.scope.is_none() && name.name != "L")
        .ok_or("no name of the workbook")?
        .clone();
    based.expression = "L*6".to_owned();
    based.name = "Based".to_owned();
    based.base_sheet = 1;
    workbook.define_name_replacing(based);
    apply(&mut workbook, &rename_name("L", Some("S2"), "K"))?;
    assert_eq!(
        expression_of(&workbook, "Based", None).as_deref(),
        Some("K*6")
    );
    Ok(())
}

#[test]
fn renaming_a_name_of_a_sheet_keeps_the_expression_of_the_renamed_name() -> TestResult {
    let mut workbook = workbook_of_names_that_read_names()?;
    apply(&mut workbook, &rename_name("L", Some("S1"), "K"))?;
    assert_eq!(
        expression_of(&workbook, "K", Some(0)).as_deref(),
        Some("S1!$B$1")
    );
    Ok(())
}

#[test]
fn renaming_a_name_of_the_workbook_rewrites_the_names_that_read_it() -> TestResult {
    let mut workbook = workbook_of_names_that_read_names()?;
    apply(&mut workbook, &rename_name("L", None, "K"))?;
    assert_eq!(
        expressions_of_the_readers_of_l(&workbook),
        ["L*2", "L*3", "K*4", "K*5"]
    );
    Ok(())
}

#[test]
fn renaming_a_name_of_the_workbook_keeps_the_expression_of_the_renamed_name() -> TestResult {
    let mut workbook = workbook_of_names_that_read_names()?;
    apply(&mut workbook, &rename_name("L", None, "K"))?;
    assert_eq!(
        expression_of(&workbook, "K", None).as_deref(),
        Some("S1!$C$1")
    );
    Ok(())
}

/// `S1` that reads `G`, an empty `S2`, the names `G` and `N` of the workbook and `N` of `S2`.
fn workbook_of_names_to_rename() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(&[
        ("S1", &[(0, 0, Value::Number(1.0), Some("G"), false)]),
        ("S2", &[]),
    ])?;
    named(&mut workbook, "G", None, "S1!$A$1");
    named(&mut workbook, "N", None, "S1!$A$2");
    named(&mut workbook, "N", Some(1), "S1!$A$3");
    Ok(workbook)
}

#[test]
fn a_name_renamed_as_one_that_exists_takes_its_place() -> TestResult {
    for new_name in ["n", "N"] {
        let mut workbook = workbook_of_names_to_rename()?;
        apply(&mut workbook, &rename_name("G", None, new_name))?;
        let found: Vec<(&str, Option<usize>, &str)> = workbook
            .names()
            .iter()
            .map(|name| (name.name.as_str(), name.scope, name.expression.as_str()))
            .collect();
        assert_eq!(
            found,
            [(new_name, None, "S1!$A$1"), ("N", Some(1), "S1!$A$3")]
        );
    }
    Ok(())
}

#[test]
fn a_name_that_read_the_replaced_one_reads_a_name_error() -> TestResult {
    let mut workbook = workbook_of_names_to_rename()?;
    named(&mut workbook, "R", None, "N*10");
    apply(&mut workbook, &rename_name("G", None, "N"))?;
    let read = workbook.names().iter().find(|name| name.name == "R");
    assert_eq!(read.map(|name| name.expression.as_str()), Some("#NAME?*10"));
    Ok(())
}

#[test]
fn a_name_that_read_one_renamed_as_add_name_refuses_reads_the_name_as_xlsx_writes_it() -> TestResult
{
    let mut workbook = workbook_of_names_to_rename()?;
    named(&mut workbook, "R", None, "G*10");
    apply(&mut workbook, &rename_name("G", None, "a b"))?;
    let read = workbook.names().iter().find(|name| name.name == "R");
    assert_eq!(read.map(|name| name.expression.as_str()), Some("a_b*10"));
    Ok(())
}

#[test]
fn a_name_takes_a_name_that_add_name_refuses() -> TestResult {
    for new_name in ["", "1x", "A1", "R1C1", "a b", "a-b"] {
        let mut workbook = workbook_of_names_to_rename()?;
        apply(&mut workbook, &rename_name("G", None, new_name))?;
        let first = workbook.names().first().map(|name| name.name.as_str());
        assert_eq!(first, Some(new_name));
    }
    Ok(())
}

#[test]
fn a_name_that_is_not_defined_in_its_scope_cannot_be_renamed() -> TestResult {
    let mut workbook = workbook_of_names_to_rename()?;
    for (name, sheet) in [("Missing", None), ("G", Some("S2"))] {
        let result = apply(&mut workbook, &rename_name(name, sheet, "X"));
        assert!(matches!(result, Err(Error::NoSuchName(_))), "{name}");
    }
    Ok(())
}

#[test]
fn a_name_of_a_missing_sheet_cannot_be_renamed() -> TestResult {
    let mut workbook = workbook_of_names_to_rename()?;
    let result = apply(&mut workbook, &rename_name("G", Some("S9"), "X"));
    assert!(matches!(result, Err(Error::NoSuchSheet(_))));
    Ok(())
}

#[test]
fn a_refused_name_rename_changes_nothing() -> TestResult {
    let mut workbook = workbook_of_names_to_rename()?;
    let before = workbook.fingerprint();
    for (name, sheet, new_name) in [("Missing", None, "X"), ("G", Some("S9"), "X")] {
        let _ = apply(&mut workbook, &rename_name(name, sheet, new_name));
    }
    assert_eq!(workbook.fingerprint(), before);
    Ok(())
}

#[test]
fn a_name_of_another_scope_is_not_a_duplicate() -> TestResult {
    let mut workbook = workbook_of_names_to_rename()?;
    apply(&mut workbook, &rename_name("N", Some("S2"), "G"))?;
    assert!(
        workbook
            .names()
            .iter()
            .any(|name| name.name == "G" && name.scope == Some(1))
    );
    Ok(())
}

#[test]
fn a_change_of_case_is_a_rename() -> TestResult {
    let mut workbook = workbook_of_names_to_rename()?;
    apply(&mut workbook, &rename_name("G", None, "g"))?;
    assert_eq!(
        workbook
            .names()
            .iter()
            .map(|name| (name.name.as_str(), name.scope))
            .collect::<Vec<_>>(),
        [("g", None), ("N", None), ("N", Some(1))]
    );
    Ok(())
}

#[test]
fn plan_recalculates_after_name_rename() -> TestResult {
    let mut workbook = book(&[("S1", &[(0, 0, Value::Number(5.0), Some("G"), false)])])?;
    named(&mut workbook, "G", None, "1+1");
    let now = sheetrs_calc::Clock::Fixed(45_000.0);
    sheetrs_ops::execute(
        &mut workbook,
        &[
            rename_name("G", None, "H"),
            ops::to_values("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 }),
        ],
        now,
        &Clipboard::new(),
    )?;
    // The cached 5 was calculated again, and the error that gave is the empty text of a value.
    assert_eq!(
        cell_in(&workbook, "S1", 0, 0)?.value,
        Value::Text("".into())
    );
    Ok(())
}

/// A sheet named `R&<D>` that `S2` reads, with the name escaped in the XML that the model keeps whole, renamed `New`.
fn workbook_with_an_escaped_sheet_name_renamed() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(&[
        ("R&<D>", &[(0, 0, Value::Number(1.0), None, false)]),
        (
            "S2",
            &[(0, 0, Value::Number(1.0), Some("'R&<D>'!A1"), false)],
        ),
    ])?;
    workbook = through_xlsx(&workbook)?;
    workbook.edit_sheet_opaque(1, |opaque| {
        opaque.frame.tail.extend_from_slice(
            br#"<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>'R&amp;&lt;D&gt;'!$A$1&gt;0</formula></cfRule></conditionalFormatting>"#,
        );
    })?;
    add_filter(&mut workbook, 0)?;
    apply(&mut workbook, &rename_sheet("R&<D>", "New"))?;
    Ok(workbook)
}

#[test]
fn an_escaped_sheet_name_is_rewritten_in_the_conditional_formats_of_the_package() -> TestResult {
    let workbook = workbook_with_an_escaped_sheet_name_renamed()?;
    let tail = opaque_tail(&workbook, "S2")?;
    assert!(tail.contains("<formula>New!$A$1&gt;0</formula>"), "{tail}");
    Ok(())
}

#[test]
fn an_escaped_sheet_name_is_rewritten_in_the_range_of_its_filter() -> TestResult {
    let workbook = workbook_with_an_escaped_sheet_name_renamed()?;
    assert_eq!(
        written_filter_names(&workbook)?,
        [r#"name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">New!$A$1:$B$3"#]
    );
    Ok(())
}

#[test]
fn an_escaped_sheet_name_is_rewritten_in_the_formulas_of_the_cells() -> TestResult {
    let workbook = workbook_with_an_escaped_sheet_name_renamed()?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("New!A1")
    );
    Ok(())
}

#[test]
fn an_undefined_name_reader_is_recalculated() -> TestResult {
    let mut workbook = book(&[(
        "S1",
        &[
            (0, 0, Value::Number(5.0), Some("H"), false),
            (0, 1, Value::Number(6.0), Some("1+1"), false),
        ],
    )])?;
    named(&mut workbook, "G", None, "1+1");
    apply(&mut workbook, &rename_name("G", None, "H"))?;
    assert_eq!(stale_of(&workbook, "S1", 0, 0), Some(true));
    assert_eq!(formula_text(&workbook, "S1", 0, 0).as_deref(), Some("H"));
    Ok(())
}

#[test]
fn a_formula_that_reads_no_name_stays_calculated_when_a_name_is_renamed_to_an_unread_one()
-> TestResult {
    let mut workbook = book(&[(
        "S1",
        &[
            (0, 0, Value::Number(5.0), Some("H"), false),
            (0, 1, Value::Number(6.0), Some("1+1"), false),
        ],
    )])?;
    named(&mut workbook, "G", None, "1+1");
    apply(&mut workbook, &rename_name("G", None, "H"))?;
    assert_eq!(stale_of(&workbook, "S1", 0, 1), Some(false));
    Ok(())
}

#[test]
fn renaming_a_name_keeps_the_shared_formulas_shared() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    named(&mut workbook, "G", None, "S1!$A$1");
    apply(&mut workbook, &rename_name("G", None, "H"))?;
    assert!(matches!(
        workbook
            .sheet("S2")
            .and_then(|view| view.get(CellPos { row: 19, col: 1 }))
            .and_then(|cell| cell.formula),
        Some(FormulaRef::Shared { .. })
    ));
    Ok(())
}

#[test]
fn renaming_a_name_changes_the_workbook() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    named(&mut workbook, "G", None, "S1!$A$1");
    let before = workbook.fingerprint();
    apply(&mut workbook, &rename_name("G", None, "H"))?;
    assert_ne!(workbook.fingerprint(), before, "the name changed");
    Ok(())
}

/// A workbook of one sheet, `S1`, and a name of the workbook called `taken`.
fn book_with_a_name() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    apply(
        &mut workbook,
        &Operation::AddName {
            target: sheetrs_ops::NameRef {
                name: "taken".to_owned(),
                sheet: None,
            },
            expression: "S1!$A$1".to_owned(),
        },
    )?;
    Ok(workbook)
}

/// The result of an operation that leaves the workbook as it was.
fn refused(operation: &Operation, workbook: &mut Workbook) -> Result<(), Error> {
    let before = workbook.fingerprint();
    let result = apply(workbook, operation);
    assert_eq!(workbook.fingerprint(), before, "{operation:?}");
    result
}

#[test]
fn sheet_operations_refuse_missing_sheet() -> TestResult {
    let mut workbook = book_with_a_name()?;
    let missing = || "Nope".to_owned();
    let runs = || vec![(0, 1)];
    let operations = [
        ops::insert_rows(&missing(), 0..1),
        ops::insert_columns(&missing(), 0..1),
        Operation::DuplicateSheet {
            sheet: missing(),
            name: None,
            position: 0,
        },
        ops::hide_rows(&missing(), lines(&runs())),
        ops::show_rows(&missing(), lines(&runs())),
        ops::hide_columns(&missing(), lines(&runs())),
        ops::show_columns(&missing(), lines(&runs())),
        Operation::hide_sheet(&missing()),
        Operation::show_sheet(&missing()),
        Operation::AddName {
            target: sheetrs_ops::NameRef {
                name: "fresh".to_owned(),
                sheet: Some(missing()),
            },
            expression: "1".to_owned(),
        },
    ];
    for operation in operations {
        assert!(
            matches!(
                refused(&operation, &mut workbook),
                Err(Error::NoSuchSheet(_))
            ),
            "{operation:?}"
        );
    }
    Ok(())
}

#[test]
fn hiding_the_only_shown_sheet_leaves_it_shown_without_an_error() -> TestResult {
    let mut workbook = book_with_a_name()?;
    apply(&mut workbook, &Operation::hide_sheet("S1"))?;
    assert_eq!(
        workbook.sheet("S1").ok_or("no sheet")?.visibility(),
        sheetrs_core::Visibility::Visible
    );
    Ok(())
}

#[test]
fn oversized_span_hiding_refused() -> TestResult {
    let mut workbook = book_with_a_name()?;
    for operation in [
        ops::hide_rows("S1", 1_048_575..1_048_575 + 2),
        ops::show_rows("S1", 1_048_575..1_048_575 + 2),
        ops::hide_columns("S1", 16_383..16_383 + 2),
        ops::show_columns("S1", 16_383..16_383 + 2),
    ] {
        assert!(
            matches!(
                refused(&operation, &mut workbook),
                Err(Error::SpanBeyondSheet)
            ),
            "{operation:?}"
        );
    }
    Ok(())
}

fn add_sheet_at_first_place(name: &str) -> Operation {
    Operation::AddSheet {
        name: name.to_owned(),
        position: 0,
    }
}

#[test]
fn an_invalid_sheet_name_gives_its_fault() -> TestResult {
    use sheetrs_ops::SheetNameFault;
    let mut workbook = book_with_a_name()?;
    for (new_name, fault) in [
        ("", SheetNameFault::Empty),
        ("'x", SheetNameFault::EdgeApostrophe),
        ("x'", SheetNameFault::EdgeApostrophe),
        ("a/b", SheetNameFault::Character('/')),
        ("a]b", SheetNameFault::Character(']')),
    ] {
        let result = refused(&add_sheet_at_first_place(new_name), &mut workbook);
        assert!(
            matches!(result, Err(Error::InvalidSheetName { fault: found, .. }) if found == fault),
            "{new_name:?}"
        );
    }
    Ok(())
}

#[test]
fn a_taken_sheet_name_is_refused_whatever_its_case() -> TestResult {
    let mut workbook = book_with_a_name()?;
    assert!(matches!(
        refused(&add_sheet_at_first_place("s1"), &mut workbook),
        Err(Error::SheetExists(_))
    ));
    Ok(())
}

#[test]
fn a_copy_with_an_invalid_name_gives_its_fault() -> TestResult {
    use sheetrs_ops::SheetNameFault;
    let mut workbook = book_with_a_name()?;
    let duplicate = Operation::DuplicateSheet {
        sheet: "S1".to_owned(),
        name: Some("a:b".to_owned()),
        position: 0,
    };
    assert!(matches!(
        apply(&mut workbook, &duplicate),
        Err(Error::InvalidSheetName {
            fault: SheetNameFault::Character(':'),
            ..
        })
    ));
    Ok(())
}

fn add_name_with_a_value_of_one(name: &str) -> Operation {
    Operation::AddName {
        target: sheetrs_ops::NameRef {
            name: name.to_owned(),
            sheet: None,
        },
        expression: "1".to_owned(),
    }
}

#[test]
fn an_invalid_name_gives_its_fault() -> TestResult {
    use sheetrs_ops::NameFault;
    let mut workbook = book_with_a_name()?;
    for (new_name, fault) in [
        ("", NameFault::Empty),
        ("1x", NameFault::Start('1')),
        ("?x", NameFault::Start('?')),
        ("a b", NameFault::Character(' ')),
        ("A1", NameFault::ReadsAsReference),
        ("R1C1", NameFault::ReadsAsReference),
        ("r", NameFault::ReadsAsReference),
    ] {
        let result = refused(&add_name_with_a_value_of_one(new_name), &mut workbook);
        assert!(
            matches!(result, Err(Error::InvalidName { fault: found, .. }) if found == fault),
            "{new_name:?}"
        );
    }
    Ok(())
}

#[test]
fn a_taken_name_is_refused_whatever_its_case() -> TestResult {
    let mut workbook = book_with_a_name()?;
    assert!(matches!(
        refused(&add_name_with_a_value_of_one("TAKEN"), &mut workbook),
        Err(Error::NameExists(_))
    ));
    Ok(())
}

fn delete_sheet(sheet: &str) -> Operation {
    Operation::delete_sheet(sheet)
}

/// Four sheets: `A` reads the others with single references and with runs of sheets.
fn sheets_that_read_each_other() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(&[
        (
            "A",
            &[
                (0, 0, Value::Number(1.0), Some("B!A1+C!A1"), false),
                (0, 1, Value::Number(2.0), Some("SUM(A:D!A1)"), false),
                (0, 2, Value::Number(3.0), Some("SUM(B:D!A1)"), false),
                (0, 3, Value::Number(4.0), Some("SUM(A:B!A1)"), false),
                (0, 4, Value::Number(5.0), Some("SUM(B:B!A1)"), false),
                (0, 5, Value::Number(6.0), Some("SUM(B!A1:A3,D!A1)"), false),
                (0, 6, Value::Number(7.0), Some("INDIRECT(\"B!A1\")"), false),
                (0, 7, Value::Number(8.0), Some("'b'!A1"), false),
                (0, 8, Value::Number(9.0), Some("SUM(D:A!A1)"), false),
            ],
        ),
        ("B", &[(0, 0, Value::Number(1.0), Some("A!A1"), false)]),
        ("C", &[(0, 0, Value::Number(1.0), Some("B!A1"), false)]),
        ("D", &[(0, 0, Value::Number(1.0), None, false)]),
    ])?;
    named(&mut workbook, "Global", None, "B!$A$1");
    named(&mut workbook, "Span", None, "B:C!$A$1");
    named(&mut workbook, "OfB", Some(1), "B!$A$1");
    named(&mut workbook, "OfC", Some(2), "B!$A$2+C!$A$1");
    named(&mut workbook, "Untouched", None, "C!$A$1");
    Ok(workbook)
}

#[test]
fn deleting_a_sheet_removes_it_from_the_list() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("B"))?;
    assert_eq!(sheet_names(&workbook), ["A", "C", "D"]);
    Ok(())
}

#[test]
fn deleting_a_sheet_makes_the_references_to_it_errors() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("B"))?;
    let read = |col: u32| formula_text(&workbook, "A", 0, col);
    assert_eq!(read(0).as_deref(), Some("#REF!+C!A1"));
    assert_eq!(read(4).as_deref(), Some("SUM(#REF!)"));
    assert_eq!(read(5).as_deref(), Some("SUM(#REF!,D!A1)"));
    assert_eq!(
        read(7).as_deref(),
        Some("#REF!"),
        "found without regard to case"
    );
    assert_eq!(formula_text(&workbook, "C", 0, 0).as_deref(), Some("#REF!"));
    Ok(())
}

#[test]
fn deleting_a_sheet_trims_the_runs_of_sheets_that_it_ends_or_starts() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("B"))?;
    let read = |col: u32| formula_text(&workbook, "A", 0, col);
    assert_eq!(
        read(1).as_deref(),
        Some("SUM(A:D!A1)"),
        "a run with B inside"
    );
    assert_eq!(
        read(2).as_deref(),
        Some("SUM(C:D!A1)"),
        "B was its first sheet"
    );
    assert_eq!(
        read(3).as_deref(),
        Some("SUM(A!A1)"),
        "B was its last sheet"
    );
    assert_eq!(
        read(8).as_deref(),
        Some("SUM(D:A!A1)"),
        "a run that is written backwards"
    );
    Ok(())
}

#[test]
fn deleting_a_sheet_leaves_the_text_of_indirect() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("B"))?;
    assert_eq!(
        formula_text(&workbook, "A", 0, 6).as_deref(),
        Some("INDIRECT(\"B!A1\")")
    );
    Ok(())
}

#[test]
fn deleting_a_sheet_makes_the_names_that_read_only_it_an_error() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("B"))?;
    let expression = |name: &str, scope: Option<usize>| expression_of(&workbook, name, scope);
    assert_eq!(expression("Global", None).as_deref(), Some("#REF!"));
    Ok(())
}

#[test]
fn deleting_a_sheet_trims_the_names_that_read_a_run_of_sheets() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("B"))?;
    let expression = |name: &str, scope: Option<usize>| expression_of(&workbook, name, scope);
    assert_eq!(expression("Span", None).as_deref(), Some("C!$A$1"));
    Ok(())
}

#[test]
fn deleting_a_sheet_leaves_the_names_that_do_not_read_it() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("B"))?;
    let expression = |name: &str, scope: Option<usize>| expression_of(&workbook, name, scope);
    assert_eq!(expression("Untouched", None).as_deref(), Some("C!$A$1"));
    Ok(())
}

#[test]
fn the_names_of_a_deleted_sheet_go_with_it() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("B"))?;
    assert_eq!(expression_of(&workbook, "OfB", Some(1)), None);
    Ok(())
}

#[test]
fn the_name_of_a_sheet_after_the_deleted_one_is_scoped_to_the_index_it_has_now() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("B"))?;
    assert_eq!(
        expression_of(&workbook, "OfC", Some(1)).as_deref(),
        Some("#REF!+C!$A$1")
    );
    Ok(())
}

#[test]
fn deleting_run_end_sheet() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("A"))?;
    apply(&mut workbook, &delete_sheet("D"))?;
    assert_eq!(sheet_names(&workbook), ["B", "C"]);
    assert_eq!(formula_text(&workbook, "B", 0, 0).as_deref(), Some("#REF!"));
    assert_eq!(formula_text(&workbook, "C", 0, 0).as_deref(), Some("B!A1"));
    assert_eq!(
        expression_of(&workbook, "Span", None).as_deref(),
        Some("B:C!$A$1")
    );
    Ok(())
}

#[test]
fn deleting_a_missing_sheet_is_reported_and_changes_nothing() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    let before = workbook.fingerprint();
    assert!(matches!(
        apply(&mut workbook, &delete_sheet("Missing")),
        Err(Error::NoSuchSheet(name)) if name == "Missing"
    ));
    assert_eq!(workbook.fingerprint(), before);
    Ok(())
}

#[test]
fn a_sheet_is_deleted_by_its_name_whatever_its_case() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    apply(&mut workbook, &delete_sheet("s1"))?;
    assert_eq!(sheet_names(&workbook), ["S2"]);
    Ok(())
}

#[test]
fn the_last_sheet_is_not_deleted() -> TestResult {
    let mut workbook = workbook_of_two_sheets_one_reading_the_other()?;
    apply(&mut workbook, &delete_sheet("s1"))?;
    let alone = workbook.fingerprint();
    assert!(matches!(
        apply(&mut workbook, &delete_sheet("S2")),
        Err(Error::LastSheet)
    ));
    assert_eq!(workbook.fingerprint(), alone);
    Ok(())
}

fn workbook_of_three_sheets_with_readers() -> Result<Workbook, Box<dyn std::error::Error>> {
    book(&[
        ("S1", &[(0, 0, Value::Number(1.0), None, false)]),
        (
            "S2",
            &[
                (0, 0, Value::Number(9.0), Some("S1!A1"), false),
                (0, 1, Value::Number(7.0), Some("1+1"), false),
            ],
        ),
        ("S3", &[(0, 0, Value::Number(5.0), None, false)]),
    ])
}

#[test]
fn deleting_a_sheet_marks_every_formula_stale() -> TestResult {
    let mut workbook = workbook_of_three_sheets_with_readers()?;
    apply(&mut workbook, &delete_sheet("S3"))?;
    assert_eq!(stale_of(&workbook, "S2", 0, 0), Some(true));
    assert_eq!(stale_of(&workbook, "S2", 0, 1), Some(true));
    Ok(())
}

#[test]
fn a_formula_that_read_a_deleted_sheet_is_an_error_when_calculated() -> TestResult {
    let mut workbook = workbook_of_three_sheets_with_readers()?;
    sheetrs_ops::execute(
        &mut workbook,
        &[delete_sheet("S1")],
        sheetrs_calc::Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    assert_eq!(
        cell_in(&workbook, "S2", 0, 0)?.value,
        Value::Error(ErrorKind::Ref)
    );
    Ok(())
}

#[test]
fn a_formula_that_read_no_deleted_sheet_is_calculated_again_after_a_deletion() -> TestResult {
    let mut workbook = workbook_of_three_sheets_with_readers()?;
    sheetrs_ops::execute(
        &mut workbook,
        &[delete_sheet("S1")],
        sheetrs_calc::Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    assert_eq!(cell_in(&workbook, "S2", 0, 1)?.value, Value::Number(2.0));
    Ok(())
}

#[test]
fn deleting_shown_sheet_shows_first_left() -> TestResult {
    let mut workbook = workbook_of_three()?;
    for name in ["A", "C"] {
        apply(&mut workbook, &Operation::hide_sheet(name))?;
    }
    let shown = |workbook: &Workbook| -> Vec<bool> {
        workbook
            .sheets()
            .map(|view| view.visibility() == sheetrs_core::Visibility::Visible)
            .collect()
    };
    assert_eq!(shown(&workbook), [false, true, false]);
    apply(&mut workbook, &delete_sheet("B"))?;
    assert_eq!(shown(&workbook), [true, false], "A is shown and C is not");
    Ok(())
}

#[test]
fn failed_deletion_after_sheet_gone_intact() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let mut builder = workbook.sheet_builder("S2");
    let anchor = CellPos { row: 0, col: 1 };
    builder.load_view(
        anchor,
        &ValueRef::Number(0.0),
        Some(FormulaRef::Text("A1+")),
        false,
        Some(SharedMember {
            group: 0,
            anchor_covers_itself: Some(true),
        }),
    )?;
    builder.set_shared_anchor(0, anchor);
    builder.load_view(
        CellPos { row: 5, col: 1 },
        &ValueRef::Number(0.0),
        Some(FormulaRef::Shared { index: 0 }),
        false,
        Some(SharedMember {
            group: 0,
            anchor_covers_itself: None,
        }),
    )?;
    builder.load_view(
        CellPos { row: 0, col: 0 },
        &ValueRef::Number(0.0),
        Some(FormulaRef::Text("S1!A1")),
        false,
        None,
    )?;
    builder.finish_loaded();
    named(&mut workbook, "N", Some(0), "S1!$A$1");
    let before = workbook.fingerprint();
    let result = apply(&mut workbook, &delete_sheet("S1"));
    assert!(matches!(result, Err(Error::SharedFormula)), "{result:?}");
    assert_eq!(workbook.fingerprint(), before);
    assert_eq!(sheet_names(&workbook), ["S1", "S2"]);
    Ok(())
}

/// `sheets_that_read_each_other` through XLSX with a conditional format of `C` that reads `B` and
/// automatic filters in `B` and `C`, and `B` deleted.
fn workbook_with_a_deleted_sheet_in_package_xml() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = through_xlsx(&sheets_that_read_each_other()?)?;
    workbook.edit_sheet_opaque(2, |opaque| {
        opaque.frame.tail.extend_from_slice(
            br#"<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>B!$A$1&gt;0</formula></cfRule></conditionalFormatting>"#,
        );
    })?;
    add_filter(&mut workbook, 1)?;
    add_filter(&mut workbook, 2)?;
    apply(&mut workbook, &delete_sheet("B"))?;
    Ok(workbook)
}

#[test]
fn a_deleted_sheet_is_an_error_in_the_conditional_formats_of_the_package() -> TestResult {
    let workbook = workbook_with_a_deleted_sheet_in_package_xml()?;
    let tail = workbook
        .sheet("C")
        .and_then(|view| view.opaque())
        .map(|opaque| String::from_utf8_lossy(&opaque.frame.tail).into_owned())
        .ok_or("no part")?;
    assert!(tail.contains("<formula>#REF!&gt;0</formula>"), "{tail}");
    Ok(())
}

#[test]
fn the_range_of_a_filter_follows_its_sheet_and_the_one_of_a_deleted_sheet_goes() -> TestResult {
    let workbook = workbook_with_a_deleted_sheet_in_package_xml()?;
    assert_eq!(
        written_filter_names(&workbook)?,
        [r#"name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">C!$A$1:$B$3"#]
    );
    Ok(())
}

#[test]
fn the_list_of_sheets_after_a_deletion_is_written_without_the_deleted_one() -> TestResult {
    let workbook = workbook_with_a_deleted_sheet_in_package_xml()?;
    let read = through_xlsx(&workbook)?;
    assert_eq!(sheet_names(&read), ["A", "C", "D"]);
    Ok(())
}

#[test]
fn a_reference_error_that_the_file_holds_alone_is_read_as_a_name_that_is_not_found() -> TestResult {
    // `LibreOffice` reads the `#REF!` that the file holds alone as a name that is not found.
    let workbook = workbook_with_a_deleted_sheet_in_package_xml()?;
    let read = through_xlsx(&workbook)?;
    assert_eq!(
        formula_text(&read, "A", 0, 0).as_deref(),
        Some("#ref!+C!A1")
    );
    Ok(())
}

#[test]
fn deleting_sheet_writes_out_shared() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    apply(&mut workbook, &delete_sheet("S1"))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 1).as_deref(),
        Some("SUM(#REF!)")
    );
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM(#REF!)")
    );
    Ok(())
}

#[test]
fn plan_calculates_before_values_after_hiding() -> TestResult {
    let mut workbook = book(&[(
        "S1",
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1, 0, Value::Number(2.0), None, false),
            (2, 0, Value::Number(4.0), None, false),
            (0, 1, Value::Number(7.0), Some("SUBTOTAL(109,A1:A3)"), false),
        ],
    )])?;
    let operations = [
        Operation::Calculate {
            now: sheetrs_calc::Clock::Fixed(45_000.0),
        },
        ops::hide_rows("S1", 1..2),
        ops::to_values("S1", CellPos { row: 0, col: 1 }, CellPos { row: 0, col: 1 }),
    ];
    sheetrs_ops::execute(
        &mut workbook,
        &operations,
        sheetrs_calc::Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    assert_eq!(cell_in(&workbook, "S1", 0, 1)?.value, Value::Number(5.0));
    Ok(())
}

#[test]
fn pasting_a_deleted_sheet_reads_the_sheet_that_has_its_position() -> TestResult {
    let mut workbook = book(&[
        ("S1", &[(0, 0, Value::Number(1.0), None, false)]),
        ("S2", &[(0, 0, Value::Number(2.0), Some("S1!A1"), false)]),
        ("S3", &[(0, 0, Value::Number(3.0), None, false)]),
    ])?;
    let clipboard = Clipboard::new();
    for operation in [
        Operation::Copy {
            target: (cell_at("S2", 0, 0)).into(),
        },
        delete_sheet("S1"),
        Operation::Paste {
            target: (cell_at("S3", 0, 0)).into(),
        },
    ] {
        sheetrs_ops::apply(
            &mut workbook,
            &operation,
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
    }
    assert_eq!(
        formula_text(&workbook, "S3", 0, 0)
            .map(|text| text.to_uppercase())
            .as_deref(),
        Some("'S2'!A1")
    );
    Ok(())
}

/// A reference of the oracle's text (`$S1.A1:$S3.A5`, `$'S1'.A:$'S3'.A`) written as one of an XLSX
/// formula (`S1:S3!A1:A5`).
fn convert_sheet_range(text: &str) -> Option<String> {
    let plain: String = text.chars().filter(|c| *c != '$' && *c != '\'').collect();
    let (left, right) = plain.split_once(':')?;
    let (first, from) = left.split_once('.')?;
    let (last, to) = right.split_once('.')?;
    Some(format!("{first}:{last}!{from}:{to}"))
}

/// A formula of `sheet_range_deletion_observations.tsv`: its XLSX text before the deletion, the one
/// the oracle left and the result the oracle showed.
struct RangeFormula {
    before: String,
    after: String,
    shown: String,
}

/// A deletion of `sheet_range_deletion_observations.tsv` (`rows S2 1 3`), the sheet that holds the
/// formulas and the formulas in the order of their rows.
type RangeCase = (String, String, Vec<RangeFormula>);

/// The deletions of `sheet_range_deletion_observations.tsv`.
fn read_sheet_range_cases(table: &str) -> Result<Vec<RangeCase>, Box<dyn std::error::Error>> {
    let mut cases: Vec<RangeCase> = Vec::new();
    let reference = |text: &str| {
        text.strip_prefix("=SUM(")?
            .strip_suffix(')')
            .map(str::to_owned)
    };
    for line in table.lines().filter(|line| !line.is_empty()) {
        let fields: Vec<&str> = line.split('\t').collect();
        let [edit, place, before, after, shown] = fields[..] else {
            return Err(format!("a line of five fields: {line}").into());
        };
        let before = reference(before)
            .and_then(|inner| convert_sheet_range(&inner))
            .ok_or("a reference before")?;
        let after = reference(after).ok_or("a reference after")?;
        let after = if after.contains("#REF!") {
            "#REF!".to_owned()
        } else {
            convert_sheet_range(&after).ok_or("a reference after")?
        };
        let formula = RangeFormula {
            before: format!("SUM({before})"),
            after: format!("SUM({after})"),
            shown: shown.to_owned(),
        };
        match cases.last_mut() {
            Some((last_edit, last_place, formulas)) if last_edit == edit && last_place == place => {
                formulas.push(formula);
            }
            _ => cases.push((edit.to_owned(), place.to_owned(), vec![formula])),
        }
    }
    Ok(cases)
}

/// The sheets `S1` to `S4`, the first three with numbers in `A1:E8`, and the formulas in column H
/// of `place` from row 11, flagged stale.
fn build_sheet_range_workbook(
    place: &str,
    formulas: &[RangeFormula],
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    for (number, name) in (1_u32..).zip(["S1", "S2", "S3", "S4"]) {
        let mut builder = workbook.sheet_builder(name);
        if number <= 3 {
            for row in 0..8_u32 {
                for col in 0..5_u32 {
                    let value = Value::Number(f64::from(number * 100 + row * 10 + col));
                    builder.set(
                        CellPos { row, col },
                        &Cell {
                            value,
                            formula: None,
                            stale: false,
                        },
                    )?;
                }
            }
        }
        if name == place {
            for (row, formula) in (10_u32..).zip(formulas) {
                builder.set(
                    CellPos { row, col: 7 },
                    &Cell {
                        value: Value::Number(0.0),
                        formula: Some(Formula::Text(formula.before.clone())),
                        stale: true,
                    },
                )?;
            }
        }
        builder.finish();
    }
    Ok(workbook)
}

/// What the oracle left of references to the sheets `S1` to `S3` when rows or columns are deleted in
/// one sheet of a workbook of four (`sheet_range_deletion_observations.tsv`, by
/// `observe_sheet_range_deletion.py`): the text of each formula and its result once the formulas
/// that the deletion flags are calculated again.
fn deletion_into_a_sheet_of_a_range(text_only: bool) -> TestResult {
    let table = std::fs::read_to_string(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../sheetrs-testkit/data/sheet_range_deletion_observations.tsv"
    ))?;
    let names = ["S1", "S2", "S3", "S4"];
    let context = sheetrs_formula::Context {
        names: &[],
        sheets: Some(&names),
    };
    let normalized = |text: &str| -> Result<String, sheetrs_formula::Error> {
        let expression = sheetrs_formula::parse(text, sheetrs_formula::Dialect::Ooxml, context)?;
        Ok(sheetrs_formula::print(
            &expression,
            sheetrs_formula::Dialect::Ooxml,
        ))
    };
    let mut found = Vec::new();
    for (edit, place, formulas) in read_sheet_range_cases(&table)? {
        let mut workbook = build_sheet_range_workbook(&place, &formulas)?;
        recalculated(&mut workbook, true)?;
        let parts: Vec<&str> = edit.split(' ').collect();
        let [kind, sheet, start, count] = parts[..] else {
            return Err(format!("an edit of four parts: {edit}").into());
        };
        let (start, count): (u32, u32) = (start.parse()?, count.parse()?);
        let rows = kind == "rows";
        let operation = if rows {
            ops::delete_rows(sheet, start..start + count)
        } else {
            ops::delete_columns(sheet, start..start + count)
        };
        apply(&mut workbook, &operation)?;
        recalculated(&mut workbook, false)?;
        for (row, formula) in (10_u32..).zip(&formulas) {
            // The formulas move when the lines deleted are in their own sheet, before them.
            let mut pos = CellPos { row, col: 7 };
            if sheet == place && rows && start + count - 1 < pos.row {
                pos.row -= count;
            }
            if sheet == place && !rows && start + count - 1 < pos.col {
                pos.col -= count;
            }
            let cell = workbook
                .sheet(&place)
                .and_then(|view| view.get(pos))
                .map(|view| view.to_cell())
                .ok_or("the formula is there")?;
            let text = match &cell.formula {
                Some(Formula::Text(text)) => normalized(text)?,
                other => format!("{other:?}"),
            };
            let shown = if formula.shown == "#REF!" {
                Value::Error(ErrorKind::Ref)
            } else {
                Value::Number(formula.shown.parse()?)
            };
            let differs = if text_only {
                text != normalized(&formula.after)?
            } else {
                cell.value != shown
            };
            if differs {
                found.push(format!(
                    "{edit} in {place}: {} is {text} = {:?}, the office {} = {}",
                    formula.before, cell.value, formula.after, formula.shown
                ));
            }
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn deletion_into_a_sheet_of_a_range_rewrites_as_the_office_does() -> TestResult {
    deletion_into_a_sheet_of_a_range(true)
}

#[test]
fn deletion_into_a_sheet_of_a_range_calculates_as_the_office_does() -> TestResult {
    deletion_into_a_sheet_of_a_range(false)
}

/// `S1` with the text `x` in `A1`, formatted with `code`.
fn workbook_with_a_formatted_x(code: &str) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    workbook.set_cell_styles(vec![
        sheetrs_core::CellStyle::default(),
        sheetrs_core::CellStyle::with_format(code),
    ]);
    let mut builder = workbook.sheet_builder("S1");
    let at = CellPos { row: 0, col: 0 };
    builder.set(
        at,
        &Cell {
            value: text("x"),
            formula: None,
            stale: false,
        },
    )?;
    builder.set_cell_style(at, 1);
    builder.finish();
    Ok(workbook)
}

/// What replacing `x` by `replacement` leaves in `A1` of a cell formatted with `code`.
fn replaced_in(code: &str, replacement: &str) -> Result<Value, Box<dyn std::error::Error>> {
    let mut workbook = workbook_with_a_formatted_x(code)?;
    apply(
        &mut workbook,
        &Operation::FindReplace {
            within: sheet_ref().into(),
            search: search("x", false),
            replacement: replacement.to_owned(),
        },
    )?;
    Ok(cell(&workbook, 0, 0).ok_or("no cell")?.value)
}

#[test]
fn a_cell_with_the_text_format_keeps_what_replaces_its_text() -> TestResult {
    assert_eq!(replaced_in("@", "'50%")?, text("'50%"));
    Ok(())
}

#[test]
fn a_date_without_a_year_takes_that_of_the_clock() -> TestResult {
    // The first day of the year of the clock is at most a year before it.
    let (now, _) = sheetrs_calc::Clock::Local.serial(sheetrs_core::DateSystem::default())?;
    let Value::Number(first) = replaced_in("General", "1/1")? else {
        return Err("not a date".into());
    };
    assert!(first <= now && now - first < 366.0, "{first} {now}");
    Ok(())
}

#[test]
fn a_format_with_only_the_place_of_a_text_is_one_of_text() -> TestResult {
    assert_eq!(replaced_in("@\" kg\"", "50%")?, text("50%"));
    Ok(())
}

#[test]
fn a_format_with_digits_beside_the_place_of_a_text_types_a_number() -> TestResult {
    assert_eq!(replaced_in("0;@", "50%")?, Value::Number(0.5));
    Ok(())
}

#[test]
fn a_plan_types_a_date_without_a_year_in_the_year_of_its_clock() -> TestResult {
    let mut workbook = workbook_with_a_formatted_x("General")?;
    sheetrs_ops::execute(
        &mut workbook,
        &[Operation::FindReplace {
            within: sheet_ref().into(),
            search: search("x", false),
            replacement: "1/1".to_owned(),
        }],
        sheetrs_calc::Clock::Fixed(36_600.0),
        &Clipboard::new(),
    )?;
    // The first of January 2000.
    assert_eq!(
        cell(&workbook, 0, 0).ok_or("no cell")?.value,
        Value::Number(36_526.0)
    );
    Ok(())
}

#[test]
fn a_cut_of_a_deleted_last_sheet_reads_its_other_references_as_lost() -> TestResult {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    let mut builder = workbook.sheet_builder("S2");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Empty,
            formula: Some(Formula::Text("B5+A1".to_owned())),
            stale: true,
        },
    )?;
    builder.finish();
    let area = |sheet: &str, col: u32| sheetrs_ops::CellsRef {
        sheet: sheet.to_owned(),
        first: CellPos { row: 0, col },
        last: CellPos { row: 0, col },
    };
    let clipboard = Clipboard::new();
    for operation in [
        Operation::Cut {
            target: area("S2", 0).into(),
        },
        Operation::Delete {
            target: sheetrs_ops::SheetRef {
                sheet: "S2".to_owned(),
            }
            .into(),
        },
        Operation::Paste {
            target: area("S1", 2).into(),
        },
    ] {
        sheetrs_ops::apply(
            &mut workbook,
            &operation,
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
    }
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let found = sheet.get(CellPos { row: 0, col: 2 }).ok_or("no cell")?;
    assert_eq!(
        found.formula,
        Some(sheetrs_core::FormulaRef::Text("#REF!+C1"))
    );
    Ok(())
}

fn formula_after_typing(replacement: &str) -> Result<Option<String>, Box<dyn std::error::Error>> {
    formula_typed_into(workbook_with_a_formatted_x("General")?, replacement)
}

fn formula_typed_into(
    mut workbook: Workbook,
    replacement: &str,
) -> Result<Option<String>, Box<dyn std::error::Error>> {
    sheetrs_ops::apply(
        &mut workbook,
        &Operation::FindReplace {
            within: sheet_ref().into(),
            search: search("x", false),
            replacement: replacement.to_owned(),
        },
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    )?;
    Ok(cell(&workbook, 0, 0)
        .and_then(|cell| cell.formula)
        .map(|formula| match formula {
            Formula::Text(text) => text.clone(),
            other @ Formula::Shared { .. } => format!("{other:?}"),
        }))
}

#[test]
fn a_typed_formula_reads_the_sheet_before_its_point() -> TestResult {
    assert_eq!(
        formula_after_typing("=$S1.B2+S1.$C$3")?.as_deref(),
        Some("'S1'!B2+'S1'!$C$3")
    );
    Ok(())
}

#[test]
fn a_typed_formula_takes_semicolons_between_arguments() -> TestResult {
    assert_eq!(
        formula_after_typing("=SUM(1.5;B2)&\"a;b.c\"")?.as_deref(),
        Some("SUM(1.5,B2)&\"a;b.c\"")
    );
    Ok(())
}

#[test]
fn a_typed_text_that_cannot_be_read_is_a_formula() -> TestResult {
    for (typed, kept) in [
        ("=SUM(1+", "SUM(1+)"),
        ("=sum(b2+c2*", "SUM(B2+C2*)"),
        ("=SUM($S1.B2;2+", "SUM('S1'!B2,2+)"),
        ("=1+*2", "1+*2"),
        ("=1,2", "1,2"),
        ("=SUM(1,2)+", "SUM(1,2)+"),
        ("=SUM(SUM(1+*", "SUM(SUM(1+*))"),
    ] {
        assert_eq!(
            formula_after_typing(typed)?.as_deref(),
            Some(kept),
            "{typed}"
        );
    }
    Ok(())
}

#[test]
fn a_typed_range_with_its_sheet_at_both_ends_is_a_formula() -> TestResult {
    assert_eq!(
        formula_after_typing("=S1.A1:S1.B2")?.as_deref(),
        Some("'S1'!A1:B2")
    );
    Ok(())
}

#[test]
fn a_typed_tilde_between_references_is_their_union() -> TestResult {
    for (typed, kept) in [
        ("=SUM(B1~B2)", "SUM((B1,B2))"),
        ("=SUM($1Q.A1~$1Q.B1)", "SUM(('1Q'!A1,'1Q'!B1))"),
        (
            "=SUM($1Q.A1~$1Q.B1:B2!$1Q.B2:C2)",
            "SUM(('1Q'!A1,'1Q'!B1:B2 '1Q'!B2:C2))",
        ),
        ("=SUM($1Q.A1:$1Q.A2~$1Q.B1)", "SUM(('1Q'!A1:A2,'1Q'!B1))"),
        (
            "=SUM($'Sales 2024'.A1~$'Sales 2024'.B1)",
            "SUM(('Sales 2024'!A1,'Sales 2024'!B1))",
        ),
        ("=SUM(B1:C1!C1:D1~E1)", "SUM((B1:C1 C1:D1,E1))"),
        ("=SUM(E1~B1:C1!C1:D1)", "SUM((E1,B1:C1 C1:D1))"),
        ("=SUM(B1:B2 ~ S1.C1~C2;1)", "SUM((B1:B2,'S1'!C1,C2),1)"),
    ] {
        assert_eq!(
            formula_after_typing(typed)?.as_deref(),
            Some(kept),
            "{typed}"
        );
    }
    Ok(())
}

#[test]
fn a_typed_exclamation_mark_is_an_intersection() -> TestResult {
    for (typed, kept) in [("=A1!B1", "A1 B1"), ("=S1.A1:B2!B1", "'S1'!A1:B2 B1")] {
        assert_eq!(
            formula_after_typing(typed)?.as_deref(),
            Some(kept),
            "{typed}"
        );
    }
    Ok(())
}

#[test]
fn a_typed_union_beside_a_value_is_a_formula() -> TestResult {
    for (typed, kept) in [
        ("=SUM(A1)~B2", "SUM(A1),B2"),
        ("=1~A1", "1,A1"),
        ("=SUM((A1)~B2)", "SUM((A1),B2)"),
        ("=-A1~B2", "-(A1,B2)"),
        ("=SUM(OFFSET(A1;0;0)!B1~C1)", "SUM(OFFSET(A1,0,0) B1,C1)"),
        ("=OFFSET(A1;0;0)~C1", "OFFSET(A1,0,0),C1"),
        ("=SUM(A1)~B2~C3", "SUM(A1),B2,C3"),
        ("=A1~B2~SUM(C3)", "A1,B2,SUM(C3)"),
        ("=SUM(SUM(A1)~B2", "SUM(SUM(A1),B2)"),
        ("=1~(A1", "1,(A1)"),
    ] {
        assert_eq!(
            formula_after_typing(typed)?.as_deref(),
            Some(kept),
            "{typed}"
        );
    }
    Ok(())
}

#[test]
fn a_typed_union_beside_a_value_keeps_its_tildes_in_ods() -> TestResult {
    let mut workbook = workbook_with_a_formatted_x("General")?;
    workbook.set_formula_grammar(sheetrs_core::FormulaGrammar::OpenFormula);
    assert_eq!(
        formula_typed_into(workbook, "=SUM(A1)~B2~C3")?.as_deref(),
        Some("of:=SUM([.A1])~[.B2]~[.C3]")
    );
    Ok(())
}

#[test]
fn what_has_no_form_in_the_grammar_of_the_workbook_stays_as_text() -> TestResult {
    for typed in [
        "=A1~B1+",
        "=",
        "=#SPILL!+1",
        "=!B7",
        "=A1!!B1",
        "=\"abc",
        "=1+[A1]",
        "=IF(1;\"a\";",
    ] {
        assert_eq!(replaced_in("General", typed)?, text(typed), "{typed}");
    }
    Ok(())
}

#[test]
fn a_typed_formula_has_its_parentheses_closed() -> TestResult {
    assert_eq!(formula_after_typing("=SUM(B2")?.as_deref(), Some("SUM(B2)"));
    Ok(())
}

#[test]
fn a_typed_array_keeps_its_rows() -> TestResult {
    assert_eq!(
        formula_after_typing("=SUM({1;2};B2)")?.as_deref(),
        Some("SUM({1;2},B2)")
    );
    Ok(())
}

#[test]
fn a_typed_formula_reads_whole_columns_of_the_sheet_before_its_point() -> TestResult {
    assert_eq!(
        formula_after_typing("=SUM(S1.B:C)")?.as_deref(),
        Some("SUM('S1'!B:C)")
    );
    Ok(())
}

#[test]
fn a_value_typed_in_an_ods_workbook_takes_its_format_to_the_written_package() -> TestResult {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let pos = CellPos { row: 0, col: 0 };
    sheet.set(
        pos,
        &Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        },
    )?;
    sheet.finish();
    let mut package = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut package)?;
    let mut workbook = sheetrs_ods::read(std::io::Cursor::new(package.into_inner()))?;
    let replace = Operation::FindReplace {
        within: sheetrs_ops::Reference::from(sheetrs_ops::CellsRef {
            sheet: "S1".to_owned(),
            first: pos,
            last: pos,
        })
        .into(),
        search: sheetrs_ops::Search {
            text: "1".to_owned(),
            matching: sheetrs_ops::Matching::Whole,
            case_sensitive: false,
            by_row: false,
            syntax: sheetrs_ops::Syntax::Text,
            look_in: sheetrs_ops::SearchIn::Values,
            filtered_rows: false,
        },
        replacement: "50%".to_owned(),
    };
    sheetrs_ops::apply(
        &mut workbook,
        &replace,
        sheetrs_ops::Clock::Local,
        &sheetrs_ops::Clipboard::new(),
    )?;
    let mut written = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    let read = sheetrs_ods::read(std::io::Cursor::new(written.into_inner()))?;
    assert_eq!(read.number_format_of(0, pos), "0.00%");
    Ok(())
}

/// Two sheets, each with a table of the columns `aa`: `data` on `S1` and `more` on `S2`, with
/// their headers at the top left of their ranges, and formulas that read them.
fn two_headed_tables() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let text = |value: &str| Cell {
        value: Value::Text(value.into()),
        formula: None,
        stale: false,
    };
    let formula = |body: &str| Cell {
        value: Value::Number(0.0),
        formula: Some(Formula::Text(body.to_owned())),
        stale: false,
    };
    for (name, header, cell, body) in [
        (
            "S1",
            CellPos { row: 0, col: 0 },
            CellPos { row: 0, col: 3 },
            "SUM(data[aa])",
        ),
        (
            "S2",
            CellPos { row: 1, col: 0 },
            CellPos { row: 0, col: 1 },
            "SUM(data[aa])+SUM(more[aa])",
        ),
    ] {
        let mut sheet = workbook.sheet_builder(name);
        sheet.set(header, &text("aa"))?;
        sheet.set(cell, &formula(body))?;
        sheet.finish();
    }
    for (sheet, name, row) in [(0, "data", 0), (1, "more", 1)] {
        workbook.add_table(
            sheet,
            sheetrs_core::Table {
                name: name.to_owned(),
                area: (
                    CellPos { row, col: 0 },
                    CellPos {
                        row: row + 1,
                        col: 0,
                    },
                ),
                header: true,
                totals: false,
                columns: vec!["aa".to_owned()],
            },
        );
    }
    Ok(workbook)
}

#[test]
fn a_structured_reference_follows_the_new_text_of_its_header() -> TestResult {
    let mut workbook = two_headed_tables()?;
    // One replacement writes the headers of both tables.
    let headers = [("S1", 0), ("S2", 1)].map(|(sheet, row)| {
        sheetrs_ops::Refs::from(sheetrs_ops::CellsRef {
            sheet: sheet.to_owned(),
            first: CellPos { row, col: 0 },
            last: CellPos { row, col: 0 },
        })
    });
    let replace = Operation::FindReplace {
        within: sheetrs_ops::Refs::Many(headers.into()),
        search: sheetrs_ops::Search {
            text: "aa".to_owned(),
            matching: sheetrs_ops::Matching::Whole,
            case_sensitive: false,
            by_row: false,
            syntax: sheetrs_ops::Syntax::Text,
            look_in: sheetrs_ops::SearchIn::Values,
            filtered_rows: false,
        },
        replacement: "cc".to_owned(),
    };
    sheetrs_ops::apply(
        &mut workbook,
        &replace,
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    )?;
    for (view, pos, expected) in [
        (0, CellPos { row: 0, col: 3 }, "SUM(data[cc])"),
        (1, CellPos { row: 0, col: 1 }, "SUM(data[cc])+SUM(more[cc])"),
    ] {
        let view = workbook.sheets().nth(view).ok_or("no sheet")?;
        assert_eq!(view.named_tables()[0].columns, ["cc"]);
        assert!(matches!(
            view.get(pos).and_then(|cell| cell.formula),
            Some(sheetrs_core::FormulaRef::Text(text)) if text == expected
        ));
    }
    Ok(())
}

#[test]
fn a_rule_that_names_a_deleted_column_of_a_table_is_written_as_the_oracle_writes_it() -> TestResult
{
    use sheetrs_core::{
        ConditionOperator, ConditionalEntry, ConditionalFormat, Table, Validation, ValidationKind,
    };
    let rule = "SUM(data[aa])+SUM(data[bb])>0";
    let area = (CellPos { row: 4, col: 4 }, CellPos { row: 4, col: 4 });
    // The texts that the oracle shows after each column of the table is deleted.
    for (column, expected) in [
        (0, "SUM(data[bb])+SUM(data[bb])>0"),
        (1, "SUM(data[aa])+SUM(data['#REF!])>0"),
    ] {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        let mut validation = Validation::new(vec![area], ValidationKind::Custom);
        rule.clone_into(&mut validation.first);
        sheet.add_validation(validation);
        sheet.add_conditional_format(ConditionalFormat {
            areas: vec![area],
            entries: vec![ConditionalEntry::Condition {
                operator: ConditionOperator::Expression,
                first: rule.to_owned(),
                second: String::new(),
                style: None,
            }],
        });
        sheet.finish();
        workbook.add_table(
            0,
            Table {
                name: "data".to_owned(),
                area: (CellPos { row: 0, col: 0 }, CellPos { row: 1, col: 1 }),
                header: true,
                totals: false,
                columns: vec!["aa".to_owned(), "bb".to_owned()],
            },
        );
        let delete = Operation::Delete {
            target: sheetrs_ops::ColumnsRef {
                sheet: "S1".to_owned(),
                first: column,
                count: 1,
            }
            .into(),
        };
        sheetrs_ops::apply(
            &mut workbook,
            &delete,
            sheetrs_ops::Clock::Local,
            &Clipboard::new(),
        )?;
        let view = workbook.sheets().next().ok_or("no sheet")?;
        assert_eq!(view.validations()[0].first, expected);
        assert!(matches!(
            &view.conditional_formats()[0].entries[0],
            ConditionalEntry::Condition { first, .. } if first == expected
        ));
    }
    Ok(())
}

#[test]
fn a_name_without_sheet_follows_the_rows_of_the_first_sheet_only() -> TestResult {
    // The oracle leaves `$B$3` when a row of the second sheet goes and writes `$B$2` when one of
    // the first does, for a name whose base cell is on the first.
    for (sheet, expected) in [("S1", "$B$2"), ("S2", "$B$3")] {
        let mut workbook = Workbook::new();
        for name in ["S1", "S2"] {
            workbook.sheet_builder(name).finish();
        }
        workbook.define_name(sheetrs_core::NamedExpression {
            name: "rng".to_owned(),
            scope: None,
            expression: "$B$3".to_owned(),
            hidden: false,
            base: CellPos { row: 0, col: 0 },
            base_sheet: 0,
        });
        let delete = Operation::Delete {
            target: sheetrs_ops::RowsRef {
                sheet: sheet.to_owned(),
                first: 0,
                count: 1,
            }
            .into(),
        };
        sheetrs_ops::apply(
            &mut workbook,
            &delete,
            sheetrs_ops::Clock::Local,
            &Clipboard::new(),
        )?;
        assert_eq!(workbook.names()[0].expression, expected, "{sheet}");
    }
    Ok(())
}

#[test]
fn a_cut_leaves_the_references_without_sheet_of_a_name_of_the_workbook() -> TestResult {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    for (name, expression) in [("loose", "$B$3"), ("placed", "S1!$B$3")] {
        workbook.define_name(sheetrs_core::NamedExpression {
            name: name.to_owned(),
            scope: None,
            expression: expression.to_owned(),
            hidden: false,
            base: CellPos { row: 0, col: 0 },
            base_sheet: 0,
        });
    }
    let clipboard = Clipboard::new();
    let cell = |row, col| sheetrs_ops::CellsRef {
        sheet: "S1".to_owned(),
        first: CellPos { row, col },
        last: CellPos { row, col },
    };
    for operation in [
        Operation::Cut {
            target: cell(2, 1).into(),
        },
        Operation::Paste {
            target: cell(6, 3).into(),
        },
    ] {
        sheetrs_ops::apply(
            &mut workbook,
            &operation,
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
    }
    let expressions: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.expression.as_str())
        .collect();
    assert_eq!(expressions, ["$B$3", "'S1'!$D$7"]);
    Ok(())
}

#[test]
fn a_shifting_paste_that_cuts_an_array_changes_nothing() -> TestResult {
    let mut workbook = array_with_source_values()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(rect("S1", (4, 0), (4, 0)))],
    )?;
    let before = workbook.fingerprint();
    // Shifting column `A` down from `A1` moves half of the array in `A1:B2`.
    run(
        &mut workbook,
        &clipboard,
        &[shifting_paste(cell_at("S1", 0, 0), PasteShift::Down)],
    )?;
    assert_eq!(workbook.fingerprint(), before);
    Ok(())
}

#[test]
fn a_range_between_names_follows_the_removal_and_the_return_of_its_end() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1, 0, Value::Number(2.0), None, false),
            (0, 2, Value::Number(0.0), Some("1"), true),
        ],
    )?;
    let name = |name: &str| sheetrs_ops::NameRef {
        name: name.to_owned(),
        sheet: None,
    };
    let add = |text: &str, expression: &str| Operation::AddName {
        target: name(text),
        expression: expression.to_owned(),
    };
    apply(&mut workbook, &add("first_one", "S1!$A$1"))?;
    apply(&mut workbook, &add("last_one", "S1!$A$2"))?;
    workbook.set_formula_text(
        0,
        CellPos { row: 0, col: 2 },
        "SUM(first_one:last_one)",
        true,
    )?;
    let mut steps = Vec::new();
    for operation in [
        None,
        Some(Operation::delete_name(name("last_one"))),
        Some(add("last_one", "S1!$A$2")),
    ] {
        if let Some(operation) = operation {
            apply(&mut workbook, &operation)?;
        }
        recalculated(&mut workbook, false)?;
        steps.push(cell(&workbook, 0, 2).map(|cell| cell.value));
    }
    assert_eq!(
        steps,
        vec![
            Some(Value::Number(3.0)),
            Some(Value::Error(ErrorKind::Name)),
            Some(Value::Number(3.0)),
        ]
    );
    Ok(())
}

/// A command that cuts an array formula is ignored, and named by its place among the operations
/// given although the deletions before it are fused into one.
#[test]
fn a_command_that_cuts_an_array_is_named_among_fused_operations() -> TestResult {
    let mut workbook = make_workbook_with_lone_array((0, 0), (2, 0))?;
    let inside: Refs = cell_at("S1", 1, 0).into();
    let operations = [
        ops::delete_rows("S1", 20..21),
        ops::delete_rows("S1", 20..21),
        Operation::Clear {
            target: inside.clone(),
            notes: Notes::Keep,
        },
        Operation::ToValues {
            target: inside.clone(),
        },
        Operation::Cut { target: inside },
        copy(cell_at("S1", 10, 0)),
        paste(cell_at("S1", 1, 0)),
    ];
    let stats = execute(
        &mut workbook,
        &operations,
        Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    assert_eq!(stats.unchanged, [2, 3, 4, 6]);
    Ok(())
}

/// A hide that is refused for the last sheet shown but hides something else did change.
#[test]
fn a_hide_that_changes_something_is_not_named() -> TestResult {
    let mut workbook = one_sheet(&[])?;
    workbook.sheet_builder("S2").finish();
    let both = Refs::of(vec![
        take_part(&workbook, &parse_address("S1!A1")?, Part::Sheet)?,
        SheetRef {
            sheet: "S2".to_owned(),
        }
        .into(),
    ]);
    let stats = execute(
        &mut workbook,
        &[Operation::Hide { target: both }],
        Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    assert_eq!(stats.unchanged, Vec::<usize>::new());
    Ok(())
}
