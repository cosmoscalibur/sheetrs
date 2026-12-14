//! The operations on a workbook built in memory.

use sheetrs_core::{
    Cell, CellPos, ErrorKind, Formula, FormulaRef, LineAttrs, LineVisibility, MAX_ROWS,
    SharedMember, Size, Value, ValueRef, Workbook,
};
use sheetrs_ops::{Clipboard, Error, Operation, apply};

type TestResult = Result<(), Box<dyn std::error::Error>>;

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
        &Operation::to_values("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 }),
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
        &Operation::to_values("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 }),
    );
    assert!(matches!(result, Err(Error::NotCalculated)));
    assert!(cell(&workbook, 0, 0).ok_or("no cell")?.formula.is_some());
    Ok(())
}

#[test]
fn a_missing_sheet_is_reported() {
    let mut workbook = Workbook::new();
    let result = apply(&mut workbook, &Operation::delete_rows("Missing", 0, 1));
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
        ("delete_first_row", a, Operation::delete_rows("S1", 0, 1)),
        ("delete_middle_row", a, Operation::delete_rows("S1", 1, 1)),
        ("delete_last_row", a, Operation::delete_rows("S1", 2, 1)),
        (
            "delete_two_rows_of_three",
            a,
            Operation::delete_rows("S1", 0, 2),
        ),
        ("delete_all_rows", a, Operation::delete_rows("S1", 0, 3)),
        ("insert_inside", a, Operation::add_rows("S1", 1, 1)),
        ("insert_before", a, Operation::add_rows("S1", 0, 1)),
        ("insert_after", a, Operation::add_rows("S1", 3, 1)),
        (
            "delete_first_column",
            wide,
            Operation::delete_columns("S1", 3, 1),
        ),
        (
            "delete_both_columns",
            wide,
            Operation::delete_columns("S1", 3, 2),
        ),
        (
            "insert_column_inside",
            wide,
            Operation::add_columns("S1", 4, 1),
        ),
        (
            "lower_array_insert_above",
            lower,
            Operation::add_rows("S1", 1, 1),
        ),
        (
            "lower_array_delete_above",
            lower,
            Operation::delete_rows("S1", 1, 2),
        ),
        (
            "right_array_insert_column_left",
            right,
            Operation::add_columns("S1", 0, 1),
        ),
        (
            "right_array_delete_column_left",
            right,
            Operation::delete_columns("S1", 0, 1),
        ),
        (
            "right_array_insert_row_inside_rows",
            right,
            Operation::add_rows("S1", 1, 1),
        ),
        (
            "right_array_insert_column_right",
            right,
            Operation::add_columns("S1", 2, 1),
        ),
        (
            "right_array_delete_whole_column",
            right,
            Operation::delete_columns("S1", 1, 1),
        ),
        (
            "array_a2_insert_at_first_row",
            from_a2,
            Operation::add_rows("S1", 1, 1),
        ),
        (
            "array_a2_insert_above_first_row",
            from_a2,
            Operation::add_rows("S1", 0, 1),
        ),
        (
            "wide_insert_at_first_column",
            wide,
            Operation::add_columns("S1", 3, 1),
        ),
        (
            "wide_insert_before_first_column",
            wide,
            Operation::add_columns("S1", 2, 1),
        ),
    ]
    .into_iter()
    .map(|(name, (first, last), operation)| (name, first, last, operation))
    .collect()
}

/// An operation that reaches part of an array formula, or inserts a line where the array starts, is refused as the office
/// refuses it, and one that moves it whole, removes it whole or leaves it alone is not.
#[test]
fn array_formula_edits_are_refused_as_the_office_refuses_them() -> TestResult {
    let table = include_str!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../sheetrs-testkit/data/array_edit_observations.tsv"
    ));
    let probes = array_probes();
    let mut seen = 0;
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let Some((name, first, last, operation)) = probes
            .iter()
            .find(|(name, ..)| Some(name) == fields.first())
        else {
            continue;
        };
        let refused = fields[1] != "ok";
        let mut workbook = make_workbook_with_lone_array(*first, *last)?;
        let result = apply(&mut workbook, operation);
        if refused {
            assert!(
                matches!(result, Err(Error::ArrayFormula)),
                "{name}: {result:?}"
            );
        } else {
            assert!(result.is_ok(), "{name}: {result:?}");
        }
        seen += 1;
    }
    assert_eq!(seen, probes.len(), "a probe of the table is missing");
    Ok(())
}

#[test]
fn sheet_and_sheets_of_a_copy_give_its_place_and_the_count() -> TestResult {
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
    let value = |sheet: &str, row: u32| {
        workbook.sheet(sheet).and_then(|view| {
            view.get(CellPos { row, col: 0 })
                .map(|cell| cell.to_cell().value)
        })
    };
    assert_eq!(value("S1", 0), Some(Value::Number(1.0)));
    assert_eq!(value("Copy", 0), Some(Value::Number(2.0)));
    assert_eq!(value("S1", 1), Some(Value::Number(2.0)));
    assert_eq!(value("Copy", 1), Some(Value::Number(2.0)));
    // A sheet that moves, and one that is added, change the place and the count they give.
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
    let value = |sheet: &str, row: u32| {
        workbook.sheet(sheet).and_then(|view| {
            view.get(CellPos { row, col: 0 })
                .map(|cell| cell.to_cell().value)
        })
    };
    assert_eq!(value("Copy", 0), Some(Value::Number(1.0)));
    assert_eq!(value("S1", 0), Some(Value::Number(2.0)));
    assert_eq!(value("S1", 1), Some(Value::Number(3.0)));
    Ok(())
}

#[test]
fn an_array_that_is_deleted_whole_goes_and_one_below_moves_up() -> TestResult {
    let mut workbook = make_workbook_with_lone_array((0, 0), (2, 0))?;
    apply(&mut workbook, &Operation::delete_rows("S1", 0, 3))?;
    assert_eq!(array_rows(&workbook)?, Vec::<(u32, u32)>::new());
    assert_eq!(workbook.sheet("S1").ok_or("no sheet")?.len(), 0);
    let mut workbook = make_workbook_with_lone_array((4, 0), (6, 0))?;
    apply(&mut workbook, &Operation::delete_rows("S1", 1, 2))?;
    assert_eq!(array_rows(&workbook)?, vec![(2, 4)]);
    let mut workbook = make_workbook_with_lone_array((0, 3), (1, 4))?;
    apply(&mut workbook, &Operation::delete_columns("S1", 3, 2))?;
    assert_eq!(array_rows(&workbook)?, Vec::<(u32, u32)>::new());
    Ok(())
}

#[test]
fn converting_part_of_an_array_is_refused() -> TestResult {
    let mut workbook = make_workbook_with_lone_array((0, 0), (2, 0))?;
    let cell = |row| CellPos { row, col: 0 };
    let result = apply(&mut workbook, &Operation::to_values("S1", cell(1), cell(1)));
    assert!(matches!(result, Err(Error::ArrayFormula)));
    assert_eq!(array_rows(&workbook)?, vec![(0, 2)]);
    Ok(())
}

#[test]
fn a_copy_repeats_over_a_range_larger_than_it_and_the_last_repeat_is_cut() -> TestResult {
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
fn a_cut_goes_in_the_first_place_of_a_larger_range_and_is_a_copy_in_the_others() -> TestResult {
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
            paste(rect("S1", (0, 2), (MAX_ROWS - 1, 3))),
        ],
    );
    assert!(matches!(result, Err(Error::UnsupportedPaste)));
    assert_eq!(held(&workbook, "S1", 0, 2).0, Value::Empty);
    Ok(())
}

#[test]
fn a_cut_stays_a_cut_when_a_repeat_of_its_paste_fails() -> TestResult {
    // An array formula of the destination in the way of the second repeat refuses the paste.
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
    assert!(matches!(result, Err(Error::ArrayFormula)));
    // Nothing was written, and the clipboard still holds the cut: pasting again puts it down.
    assert_eq!(held(&workbook, "S1", 5, 4).0, Value::Empty);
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
fn a_copy_repeats_into_another_sheet_and_a_cut_repoints_the_readers() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 1, Value::Number(2.0), None, false),
            (3, 0, Value::Number(2.0), Some("A1+1"), false),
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
    // The formula that reads the cut cells follows them to the first place only.
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (0, 1))),
            paste(rect("S1", (5, 0), (5, 4))),
        ],
    )?;
    assert_eq!(clip_formula(&workbook, "S1", 3, 0).as_deref(), Some("A6+1"));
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

#[test]
fn whole_rows_repeat_over_rows_and_are_refused_over_several_columns() -> TestResult {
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
    run(
        &mut workbook,
        &clipboard,
        &[copy(rows), paste(rect("S1", (4, 0), (8, 0)))],
    )?;
    // The two rows repeat, and the last repeat is cut after its first row.
    for (row, value) in [(4, 1.0), (5, 2.0), (6, 1.0), (7, 2.0), (8, 1.0)] {
        assert_eq!(held(&workbook, "S1", row, 0).0, Value::Number(value));
    }
    assert_eq!(held(&workbook, "S1", 9, 0).0, Value::Empty);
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
            Operation::add_rows("S1", 0, 1),
            Operation::delete_rows("S1", 0, 1),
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
    // The formula of the sheet keeps the name it read.
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 1).as_deref(),
        Some("SUM(gone)+scoped")
    );
    Ok(())
}

#[test]
fn searching_values_looks_at_what_each_replacement_leaves_in_the_readers() -> TestResult {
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
            .map(|part| String::from_utf8_lossy(&part.bytes).into_owned())
            .unwrap_or_default()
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
/// (`note_observations.tsv`): they move with their cells and the one of a deleted line goes.
#[test]
fn notes_follow_the_lines_that_are_inserted_or_deleted_as_the_office_has_them() -> TestResult {
    let table = std::fs::read_to_string(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../sheetrs-testkit/data/note_observations.tsv"
    ))?;
    let operations: Vec<(&str, Operation)> = vec![
        ("delete_row_before", Operation::delete_rows("S1", 0, 1)),
        ("delete_row_of_a_note", Operation::delete_rows("S1", 1, 1)),
        ("delete_rows_two_notes", Operation::delete_rows("S1", 1, 2)),
        (
            "delete_row_without_notes",
            Operation::delete_rows("S1", 4, 1),
        ),
        (
            "delete_column_before",
            Operation::delete_columns("S1", 0, 1),
        ),
        (
            "delete_column_of_a_note",
            Operation::delete_columns("S1", 1, 1),
        ),
        (
            "delete_columns_two_notes",
            Operation::delete_columns("S1", 1, 2),
        ),
        ("insert_row_before_all", Operation::add_rows("S1", 0, 1)),
        ("insert_row_between", Operation::add_rows("S1", 2, 1)),
        ("insert_rows_two", Operation::add_rows("S1", 1, 2)),
        (
            "insert_column_before_all",
            Operation::add_columns("S1", 0, 1),
        ),
        ("insert_column_between", Operation::add_columns("S1", 2, 1)),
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
        if comments != expected || placed != expected {
            found.push(format!(
                "{name}: office {expected:?}, texts {comments:?}, drawing {placed:?}"
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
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
fn deleting_columns_moves_cells_formulas() -> TestResult {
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
    apply(&mut workbook, &Operation::delete_columns("S1", 1, 1))?;
    assert_eq!(
        cell(&workbook, 0, 1).ok_or("no cell")?.value,
        Value::Number(3.0)
    );
    let moved = cell(&workbook, 1, 1).ok_or("no cell")?;
    assert_eq!(moved.formula, Some(Formula::Text("A1+B1".to_owned())));
    assert!(cell(&workbook, 1, 2).is_none());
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
    apply(&mut workbook, &Operation::delete_rows("S1", 1, 2))?;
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
    let result = apply(&mut workbook, &Operation::delete_rows("S1", 1, 1));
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
    let result = apply(&mut workbook, &Operation::delete_rows("S1", u32::MAX, 2));
    assert!(matches!(result, Err(Error::SpanBeyondSheet)));
}

#[test]
fn values_replacement_keeps_shared_formulas() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    apply(
        &mut workbook,
        &Operation::to_values("S2", CellPos { row: 0, col: 1 }, CellPos { row: 0, col: 1 }),
    )?;
    assert_eq!(formula_text(&workbook, "S2", 0, 1), None);
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A20:A24)")
    );
    Ok(())
}

#[test]
fn values_replacement_writes_out_shared_members_in_every_batch_of_columns() -> TestResult {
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
    apply(&mut workbook, &Operation::to_values("S2", anchor, anchor))?;
    for (col, text) in [
        (5, "SUM('S1'!E1:E5)"),
        (21, "SUM('S1'!U1:U5)"),
        (41, "SUM('S1'!AO1:AO5)"),
    ] {
        assert_eq!(formula_text(&workbook, "S2", 0, col).as_deref(), Some(text));
    }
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
    apply(&mut workbook, &Operation::delete_rows("S1", 1, 1))?;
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

#[test]
fn find_reads_patterns_and_skips_filtered_rows() -> TestResult {
    use sheetrs_ops::Syntax::{Regex, Text, Wildcards};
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
    let found = |workbook: &Workbook, query: &str, syntax, filtered_rows| {
        let query = sheetrs_ops::Search {
            syntax,
            filtered_rows,
            case_sensitive: false,
            matching: sheetrs_ops::Matching::Contains,
            ..search(query, false)
        };
        sheetrs_ops::find(workbook, &[sheet_ref()], &query).map(|cells| positions(&cells))
    };
    assert_eq!(
        found(&workbook, "a.c", Regex, false)?,
        [(0, 0), (1, 0), (3, 0)]
    );
    assert_eq!(found(&workbook, "a\\*c", Wildcards, false)?, [(1, 0)]);
    assert_eq!(
        found(&workbook, "a?c", Wildcards, false)?,
        [(0, 0), (1, 0), (3, 0)]
    );
    assert_eq!(found(&workbook, "SS", Text, false)?, [(2, 0)]);
    assert_eq!(found(&workbook, "[", Regex, false)?, []);
    let filtered = LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    };
    workbook.replace_row_attrs(0, 1, 1, &filtered)?;
    assert_eq!(found(&workbook, "a?c", Wildcards, false)?, [(0, 0), (3, 0)]);
    assert_eq!(
        found(&workbook, "a?c", Wildcards, true)?,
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

#[test]
fn find_matches_a_whole_cell_or_a_part_with_or_without_case() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("Total"), None, false),
            (1, 0, text("total sales"), None, false),
            (2, 0, Value::Number(1.0), None, false),
        ],
    )?;
    let mut query = search("total", false);
    assert_eq!(
        positions(&sheetrs_ops::find(&workbook, &[sheet_ref()], &query)?),
        []
    );
    query.case_sensitive = false;
    assert_eq!(
        positions(&sheetrs_ops::find(&workbook, &[sheet_ref()], &query)?),
        [(0, 0)]
    );
    query.matching = sheetrs_ops::Matching::Contains;
    assert_eq!(
        positions(&sheetrs_ops::find(&workbook, &[sheet_ref()], &query)?),
        [(0, 0), (1, 0)]
    );
    Ok(())
}

#[test]
fn find_missing_target_errors() {
    let workbook = Workbook::new();
    assert!(matches!(
        sheetrs_ops::find(&workbook, &[sheet_ref()], &search("x", false)),
        Err(Error::NoSuchSheet(_))
    ));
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

#[test]
fn find_visits_the_range_of_a_name() -> TestResult {
    let workbook = named_book(&[
        ("block", None, "S2!$A$1:$A$2"),
        ("block", Some(0), "S1!$B$1:$B$2"),
    ])?;
    let found = |reference: &sheetrs_ops::Reference, scope: Option<&[sheetrs_ops::Reference]>| {
        sheetrs_ops::find(
            &workbook,
            scope.unwrap_or(std::slice::from_ref(reference)),
            &search("x", false),
        )
    };
    // The name of the workbook points at another sheet; the one of the sheet is not the same name.
    assert_eq!(
        positions(&found(&name_ref("BLOCK", None), None)?),
        [(0, 0), (1, 0)]
    );
    assert_eq!(
        positions(&found(&name_ref("block", Some("S1")), None)?),
        [(0, 1), (1, 1)]
    );
    let scope = [name_ref("block", None), cell_at("S1", 0, 0)];
    let cells = found(&sheet_ref(), Some(&scope))?;
    assert_eq!(cells[0].sheet, "S2");
    assert_eq!(positions(&cells), [(0, 0), (1, 0), (0, 0)]);
    Ok(())
}

#[test]
fn name_lookup_own_scope_only() -> TestResult {
    let workbook = named_book(&[
        ("only_global", None, "S1!$A$1"),
        ("only_sheet", Some(0), "S1!$A$1"),
    ])?;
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
    assert_eq!(value("S2", 1, 0), text("x"));
    assert_eq!(value("S1", 0, 0), text("x"));
    Ok(())
}

fn clear_of(sources: Vec<sheetrs_ops::Refs>) -> Operation {
    Operation::Clear {
        target: sheetrs_ops::Refs::Many(sources),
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
fn a_selection_checks_the_range_of_a_name_first() -> TestResult {
    let mut workbook = named_book(&[("block", None, "S1!$A$1:$A$2"), ("lost", None, "#REF!")])?;
    let clipboard = Clipboard::new();
    let before = workbook.fingerprint();
    let refused = sheetrs_ops::apply_in(
        &mut workbook,
        &clear_of(vec![from_references(vec![
            name_ref("block", None),
            name_ref("lost", None),
        ])]),
        &clipboard,
    );
    assert!(matches!(refused, Err(Error::NotARange(_))));
    assert_eq!(workbook.fingerprint(), before);
    sheetrs_ops::apply_in(
        &mut workbook,
        &clear_of(vec![from_references(vec![name_ref("block", None)])]),
        &clipboard,
    )?;
    let value =
        |row: u32, col: u32| cell(&workbook, row, col).map_or(Value::Empty, |held| held.value);
    assert_eq!(value(0, 0), Value::Empty);
    assert_eq!(value(1, 0), Value::Empty);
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
    assert_eq!(at("S1", 0), Some(text("x")));
    Ok(())
}

#[test]
fn find_covers_the_lines_between_swapped_corners() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("x"), None, false),
            (0, 3, text("x"), None, false),
            (4, 3, text("x"), None, false),
        ],
    )?;
    let columns = |first, count| -> sheetrs_ops::Reference {
        sheetrs_ops::ColumnsRef {
            sheet: "S1".to_owned(),
            first,
            count,
        }
        .into()
    };
    let rows = sheetrs_ops::RowsRef {
        sheet: "S1".to_owned(),
        first: 4,
        count: 1,
    }
    .into();
    let query = search("x", false);
    let found = |target, query: &sheetrs_ops::Search| {
        sheetrs_ops::find(&workbook, &[target], query).map(|cells| positions(&cells))
    };
    assert_eq!(found(columns(3, 1), &query)?, [(0, 3), (4, 3)]);
    assert_eq!(found(columns(3, 0), &query)?, []);
    assert_eq!(found(rows, &query)?, [(4, 3)]);
    let swapped = sheetrs_ops::CellsRef {
        sheet: "S1".to_owned(),
        first: CellPos { row: 4, col: 3 },
        last: CellPos { row: 0, col: 0 },
    }
    .into();
    assert_eq!(found(swapped, &query)?, [(0, 0), (0, 3), (4, 3)]);
    assert_eq!(found(sheet_ref(), &search("", false))?, []);
    Ok(())
}

#[test]
fn clearing_range_keeps_style() -> TestResult {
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
        },
    )?;
    for row in 0..3 {
        let emptied = cell(&workbook, row, 0).ok_or("the cell is gone")?;
        assert_eq!(emptied.value, Value::Empty);
        assert_eq!(emptied.formula, None);
    }
    let reader = cell(&workbook, 0, 1).ok_or("the cell is gone")?;
    assert!(reader.stale, "the formula that read A1 is calculated again");
    let styled = workbook
        .sheet("S1")
        .ok_or("no sheet")?
        .styled_cells()
        .filter(|(_, style)| *style == 5)
        .count();
    assert_eq!(styled, 5, "the emptied cells keep their style");
    assert_eq!(
        cell(&workbook, 0, 2).ok_or("the cell is gone")?.value,
        Value::Number(7.0)
    );
    Ok(())
}

#[test]
fn clearing_missing_sheet_reported() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    let clear = |sheet: &str| Operation::Clear {
        target: sheetrs_ops::SheetRef {
            sheet: sheet.to_owned(),
        }
        .into(),
    };
    assert!(matches!(
        apply(&mut workbook, &clear("Other")),
        Err(Error::NoSuchSheet(_))
    ));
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

#[test]
fn clearing_array_needs_whole_array() -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.fill_array(
        CellPos { row: 0, col: 0 },
        CellPos { row: 2, col: 0 },
        "ROW(1:3)",
    )?;
    builder.finish();
    let cut = apply(
        &mut workbook,
        &clear_cells("S1", CellPos { row: 0, col: 0 }, CellPos { row: 1, col: 0 }),
    );
    assert!(matches!(cut, Err(Error::ArrayFormula)));
    apply(
        &mut workbook,
        &clear_cells("S1", CellPos { row: 0, col: 0 }, CellPos { row: 2, col: 0 }),
    )?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(view.array_areas().len(), 0);
    Ok(())
}

#[test]
fn clearing_lines_keeps_rest_readable() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("x"), None, false),
            (3, 2, text("y"), None, false),
        ],
    )?;
    shared_sheet(&mut workbook)?;
    let lines = |target: sheetrs_ops::Reference| Operation::Clear {
        target: (target).into(),
    };
    apply(
        &mut workbook,
        &lines(
            sheetrs_ops::RowsRef {
                sheet: "S1".to_owned(),
                first: 0,
                count: 1,
            }
            .into(),
        ),
    )?;
    apply(
        &mut workbook,
        &lines(
            sheetrs_ops::ColumnsRef {
                sheet: "S1".to_owned(),
                first: 2,
                count: 1,
            }
            .into(),
        ),
    )?;
    assert_eq!(cell(&workbook, 0, 0).ok_or("gone")?.value, Value::Empty);
    assert_eq!(cell(&workbook, 3, 2).ok_or("gone")?.value, Value::Empty);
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
        hidden: false,
    }
}

#[test]
fn deleting_name_marks_formulas() -> TestResult {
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
    let target = |sheet: Option<&str>| {
        Operation::delete_name(sheetrs_ops::NameRef {
            name: "g".to_owned(),
            sheet: sheet.map(str::to_owned),
        })
    };
    apply(&mut workbook, &target(Some("S1")))?;
    assert_eq!(workbook.names().len(), 1);
    assert_eq!(workbook.names()[0].scope, None);
    assert!(cell(&workbook, 0, 1).ok_or("gone")?.stale);
    assert!(!cell(&workbook, 0, 2).ok_or("gone")?.stale);
    apply(&mut workbook, &target(None))?;
    assert_eq!(workbook.names().len(), 0);
    workbook.define_name(name_of("G", None));
    workbook.define_name(name_of("G", Some(0)));
    apply(&mut workbook, &target(None))?;
    assert_eq!(workbook.names().len(), 1);
    assert_eq!(workbook.names()[0].scope, Some(0));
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
    // A name that was never defined is in lower case in a formula that is written again, as in the oracle.
    assert_eq!(text(1).as_deref(), Some("Text(\"SUM(myname)+other_one\")"));
    Ok(())
}

#[test]
fn deleting_missing_name_reported() {
    let mut workbook = Workbook::new();
    let _ = put(
        &mut workbook,
        &[(0, 1, Value::Number(2.0), Some("G+1"), false)],
    );
    let delete = |sheet: Option<&str>| {
        Operation::delete_name(sheetrs_ops::NameRef {
            name: "g".to_owned(),
            sheet: sheet.map(str::to_owned),
        })
    };
    assert!(matches!(
        apply(&mut workbook, &delete(None)),
        Err(Error::NoSuchName(_))
    ));
    assert!(matches!(
        apply(&mut workbook, &delete(Some("Other"))),
        Err(Error::NoSuchSheet(_))
    ));
    assert!(
        !cell(&workbook, 0, 1).is_some_and(|reader| reader.stale),
        "a refused deletion changes nothing"
    );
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

#[test]
fn adding_name_marks_formulas() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 1, Value::Number(2.0), Some("G+1"), false),
            (0, 2, Value::Number(2.0), Some("A1+1"), false),
        ],
    )?;
    apply(&mut workbook, &add_name("G", None))?;
    assert_eq!(workbook.names().len(), 1);
    assert_eq!(workbook.names()[0].expression, "S1!$A$1");
    assert!(cell(&workbook, 0, 1).ok_or("gone")?.stale);
    assert!(!cell(&workbook, 0, 2).ok_or("gone")?.stale);
    // The same name in the scope of a sheet is another name.
    apply(&mut workbook, &add_name("g", Some("S1")))?;
    assert_eq!(workbook.names().len(), 2);
    Ok(())
}

#[test]
fn existing_invalid_name_refused() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    apply(&mut workbook, &add_name("Total", None))?;
    assert!(matches!(
        apply(&mut workbook, &add_name("TOTAL", None)),
        Err(Error::NameExists(_))
    ));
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
    assert!(matches!(
        apply(&mut workbook, &add_name("n", Some("Other"))),
        Err(Error::NoSuchSheet(_))
    ));
    assert_eq!(
        workbook.names(),
        before,
        "every refusal leaves the names as they were"
    );
    assert!(!cell(&workbook, 0, 0).ok_or("gone")?.stale);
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
    sheetrs_ops::apply_in(
        &mut workbook,
        &clear_of(vec![
            from_references(vec![cell_at("S1", 0, 0)]),
            from_references(vec![cell_at("S1", 2, 2)]),
        ]),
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
    sheetrs_ops::apply_in(
        &mut workbook,
        &values_of(vec![from_references(vec![cell_at("S1", 0, 0)])]),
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
    let result = sheetrs_ops::apply_in(
        &mut workbook,
        &clear_of(vec![from_references(vec![
            cell_at("S1", 0, 0),
            name.into(),
        ])]),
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
    sheetrs_ops::find_replace(workbook, within, &query, replacement)
}

#[test]
fn replacing_whole_cell_or_every_occurrence() -> TestResult {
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
    assert_eq!(cell(&workbook, 2, 0).ok_or("gone")?.value, text("other"));
    query.matching = sheetrs_ops::Matching::Whole;
    query.text = "x".to_owned();
    assert_eq!(
        replace(&mut workbook, &query, "y", sheetrs_ops::SearchIn::Values)?,
        1
    );
    assert_eq!(cell(&workbook, 1, 0).ok_or("gone")?.value, text("y"));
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

#[test]
fn replacing_formulas_keeps_formulas() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("foobar"), Some("\"foo\"&\"bar\""), false),
            (1, 0, text("foobar"), Some("\"foo\"&\"bar\""), false),
        ],
    )?;
    let mut query = search("foo", false);
    query.matching = sheetrs_ops::Matching::Contains;
    replace_in(
        &mut workbook,
        &[cell_at("S1", 1, 0)],
        &query,
        "zap",
        sheetrs_ops::SearchIn::Values,
    )?;
    let second = cell(&workbook, 1, 0).ok_or("gone")?;
    assert_eq!(second.formula, None);
    assert_eq!(second.value, text("zapbar"));
    let scope: Vec<sheetrs_ops::Reference> = vec![cell_at("S1", 0, 0), cell_at("S1", 0, 0)];
    let count = replace_in(
        &mut workbook,
        &scope,
        &query,
        "zap",
        sheetrs_ops::SearchIn::Formulas,
    )?;
    assert_eq!(count, 1, "a cell covered twice changes once");
    let first = cell(&workbook, 0, 0).ok_or("gone")?;
    assert_eq!(
        first.formula,
        Some(Formula::Text("\"zap\"&\"bar\"".to_owned()))
    );
    assert!(first.stale);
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
    let name = sheetrs_ops::NameRef {
        name: "n".to_owned(),
        sheet: None,
    }
    .into();
    let result = replace_in(
        &mut workbook,
        &[name],
        &query,
        "9",
        sheetrs_ops::SearchIn::Values,
    );
    assert!(matches!(result, Err(Error::NoSuchName(_))));
    Ok(())
}

#[test]
fn replacing_shared_formula_splits_cells() -> TestResult {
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
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A20:A24)")
    );
    Ok(())
}

#[test]
fn replacing_values_unshares_formula() -> TestResult {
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
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A20:A24)")
    );
    Ok(())
}

#[test]
fn failed_replacement_changes_nothing() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("foo"), None, false),
            (1, 0, Value::Number(0.0), Some("1+2"), true),
        ],
    )?;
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
    // A formula that is not calculated has no result to look at.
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

#[test]
fn replacing_ods_formula_keeps_prefix() -> TestResult {
    let mut workbook = Workbook::new();
    workbook.set_formula_grammar(sheetrs_core::FormulaGrammar::OpenFormula);
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(2.0), Some("of:=1+1"), false),
            (1, 0, Value::Number(2.0), Some("msoxl:=1+1"), false),
        ],
    )?;
    let mut query = search("of", false);
    query.matching = sheetrs_ops::Matching::Contains;
    assert_eq!(
        replace(&mut workbook, &query, "x", sheetrs_ops::SearchIn::Formulas)?,
        0
    );
    query.text = "1".to_owned();
    replace(&mut workbook, &query, "3", sheetrs_ops::SearchIn::Formulas)?;
    assert_eq!(
        formula_text(&workbook, "S1", 0, 0).as_deref(),
        Some("of:=3+3")
    );
    // A formula written with another prefix is searched and written as it is.
    assert_eq!(
        formula_text(&workbook, "S1", 1, 0).as_deref(),
        Some("msoxl:=3+3")
    );
    Ok(())
}

#[test]
fn letters_that_fold_to_several_are_replaced_once() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("Straße"), None, false),
            (1, 0, text("a\nc"), None, false),
        ],
    )?;
    let query = sheetrs_ops::Search {
        case_sensitive: false,
        matching: sheetrs_ops::Matching::Contains,
        ..search("s", false)
    };
    let found = sheetrs_ops::find(&workbook, &[sheet_ref()], &query)?;
    assert_eq!(positions(&found), [(0, 0)]);
    replace(&mut workbook, &query, "x", sheetrs_ops::SearchIn::Values)?;
    assert_eq!(cell(&workbook, 0, 0).ok_or("gone")?.value, text("xtraxe"));
    // A wildcard `*` crosses a line break, as in the oracle.
    let query = sheetrs_ops::Search {
        syntax: sheetrs_ops::Syntax::Wildcards,
        ..search("a*c", false)
    };
    replace(&mut workbook, &query, "Q", sheetrs_ops::SearchIn::Values)?;
    assert_eq!(cell(&workbook, 1, 0).ok_or("gone")?.value, text("Q"));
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
    let result = sheetrs_ops::apply_in(
        &mut workbook,
        &values_of(vec![from_references(vec![
            cell_at("S1", 0, 0),
            name.into(),
        ])]),
        &Clipboard::new(),
    );
    assert!(matches!(result, Err(Error::NoSuchName(_))));
    assert!(cell(&workbook, 0, 0).ok_or("gone")?.formula.is_some());
    Ok(())
}

#[test]
fn calculate_and_calculate_all_differ_in_the_cells_they_calculate() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(0.0), Some("1+2"), true),
            (1, 0, Value::Number(0.0), Some("2+2"), false),
        ],
    )?;
    let now = sheetrs_calc::Clock::Fixed(45_000.0);
    apply(&mut workbook, &Operation::Calculate { now })?;
    assert_eq!(
        cell(&workbook, 0, 0).ok_or("gone")?.value,
        Value::Number(3.0)
    );
    assert_eq!(
        cell(&workbook, 1, 0).ok_or("gone")?.value,
        Value::Number(0.0),
        "a cache that is not stale is not calculated again"
    );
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
    let hide = |runs: Vec<(u32, u32)>| Operation::hide_rows("S1", &runs);
    apply(&mut workbook, &hide(vec![(2, 1)]))?;
    assert!(matches!(
        apply(&mut workbook, &hide(vec![(5, 1), (1_048_575, 2)])),
        Err(Error::SpanBeyondSheet)
    ));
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
    let hide = Operation::hide_rows("S1", &[(0, 3)]);
    apply(&mut workbook, &hide)?;
    let show = Operation::show_rows("S1", &[(1, 5)]);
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
fn hiding_rows_marks_only_the_formulas_that_read_them() -> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    // The subtotals read `A1:A5`: rows far below do not reach them, so nothing is marked.
    apply(&mut workbook, &Operation::hide_rows("S1", &[(100, 3)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    apply(&mut workbook, &Operation::show_rows("S1", &[(100, 3)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    // One of the rows that they read marks the formulas that leave out hidden rows and the ones that read them.
    apply(&mut workbook, &Operation::hide_rows("S1", &[(4, 1)]))?;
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
    apply(&mut workbook, &Operation::hide_rows("S1", &[(100, 1)]))?;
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

#[test]
fn hiding_rows_marks_only_dependent_formulas() -> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    let rows = |hide: bool, runs: &[(u32, u32)]| {
        let (sheet, runs) = ("S1".to_owned(), runs.to_vec());
        if hide {
            Operation::hide_rows(&sheet, &runs)
        } else {
            Operation::show_rows(&sheet, &runs)
        }
    };
    // `C1`, `C3` and `C10` leave out hidden rows, `C6` and `C7` read `C1`, and `C8` reads it too.
    let marked = [0, 2, 5, 6, 7, 9];
    apply(&mut workbook, &rows(true, &[(1, 2)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, marked);
    // A calculation of the stale formulas gives what a calculation of all of them gives.
    let mut all = workbook.clone();
    recalculated(&mut workbook, false)?;
    recalculated(&mut all, true)?;
    assert_eq!(values_of_column_c(&workbook), values_of_column_c(&all));
    assert_eq!(
        cell(&workbook, 0, 2).map(|cell| cell.value),
        Some(Value::Number(1.0 + 8.0 + 16.0))
    );
    assert_eq!(
        cell(&workbook, 5, 2).map(|cell| cell.value),
        Some(Value::Number(26.0))
    );
    // Showing marks them again; hiding rows that are hidden, or showing rows that are not, marks
    // none, and neither does a sheet without such a formula.
    let mut calculated = workbook.clone();
    apply(&mut calculated, &rows(true, &[(1, 2)]))?;
    apply(&mut calculated, &rows(false, &[(8, 3)]))?;
    assert_eq!(stale_in_column_c(&calculated)?, Vec::<u32>::new());
    apply(&mut workbook, &rows(false, &[(2, 1)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, marked);
    let mut all = workbook.clone();
    recalculated(&mut workbook, false)?;
    recalculated(&mut all, true)?;
    assert_eq!(values_of_column_c(&workbook), values_of_column_c(&all));
    let mut plain = Workbook::new();
    put(
        &mut plain,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (0, 2, Value::Number(1.0), Some("SUM(A1:A5)"), false),
            (1, 2, Value::Number(1.0), Some("SUBTOTAL(9,A1:A5)"), false),
        ],
    )?;
    apply(&mut plain, &rows(true, &[(1, 2)]))?;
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

#[test]
fn showing_filtered_row_marks_dependents() -> TestResult {
    let mut workbook = workbook_of_subtotals()?;
    workbook.replace_row_attrs(0, 1, 2, &filtered_line())?;
    recalculated(&mut workbook, true)?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    let rows = |hide: bool, runs: &[(u32, u32)]| {
        let (sheet, runs) = ("S1".to_owned(), runs.to_vec());
        if hide {
            Operation::hide_rows(&sheet, &runs)
        } else {
            Operation::show_rows(&sheet, &runs)
        }
    };
    // Hiding a filtered row by hand leaves it filtered: nothing changes and nothing is marked.
    apply(&mut workbook, &rows(true, &[(1, 1)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, Vec::<u32>::new());
    assert_eq!(row_visibility(&workbook, 1), Some(LineVisibility::Filtered));
    // Hiding a shown row by hand marks the formulas that leave out hidden rows, but not the
    // `SUBTOTAL` that leaves out only the filtered ones.
    apply(&mut workbook, &rows(true, &[(4, 1)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, [0, 2, 5, 6, 7, 9]);
    recalculated(&mut workbook, false)?;
    // Showing a filtered row marks every formula that leaves out filtered rows, `C2` included,
    // and showing a row hidden by hand marks the ones that leave out hidden rows.
    apply(&mut workbook, &rows(false, &[(1, 1)]))?;
    assert_eq!(row_visibility(&workbook, 1), None);
    assert_eq!(stale_in_column_c(&workbook)?, [0, 1, 2, 5, 6, 7, 9]);
    let mut all = workbook.clone();
    recalculated(&mut workbook, false)?;
    recalculated(&mut all, true)?;
    assert_eq!(values_of_column_c(&workbook), values_of_column_c(&all));
    apply(&mut workbook, &rows(false, &[(4, 1)]))?;
    assert_eq!(stale_in_column_c(&workbook)?, [0, 2, 5, 6, 7, 9]);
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
    apply(&mut workbook, &Operation::hide_rows("S1", &[(0, 1)]))?;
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

#[test]
fn names_follow_a_sheet_added_at_a_position() -> TestResult {
    let mut workbook = workbook_of_three()?;
    workbook.define_name(sheetrs_core::NamedExpression {
        name: "n".to_owned(),
        scope: Some(1),
        expression: "B!$A$1".to_owned(),
        hidden: false,
    });
    let add = |name: &str, position: usize| Operation::AddSheet {
        name: name.to_owned(),
        position,
    };
    apply(&mut workbook, &add("X", 1))?;
    apply(&mut workbook, &add("Y", 99))?;
    assert_eq!(sheet_names(&workbook), ["A", "X", "B", "C", "Y"]);
    assert_eq!(workbook.names()[0].scope, Some(2), "the name stays with B");
    for (name, refused) in [
        ("x", "exists"),
        ("", "invalid"),
        ("a/b", "invalid"),
        ("'q", "invalid"),
        ("q'", "invalid"),
        ("a]b", "invalid"),
    ] {
        let result = apply(&mut workbook, &add(name, 0));
        match refused {
            "exists" => assert!(matches!(result, Err(Error::SheetExists(_)))),
            _ => assert!(matches!(result, Err(Error::InvalidSheetName { .. }))),
        }
    }
    apply(&mut workbook, &add("it's", 0))?;
    assert_eq!(sheet_names(&workbook).len(), 6);
    Ok(())
}

#[test]
fn names_follow_a_sheet_that_moves() -> TestResult {
    let mut workbook = workbook_of_three()?;
    for scope in [0, 1, 2] {
        workbook.define_name(sheetrs_core::NamedExpression {
            name: format!("n{scope}"),
            scope: Some(scope),
            expression: "A!$A$1".to_owned(),
            hidden: false,
        });
    }
    let move_to = |sheet: &str, position: usize| Operation::MoveSheet {
        sheet: sheet.to_owned(),
        position,
    };
    apply(&mut workbook, &move_to("A", 99))?;
    assert_eq!(sheet_names(&workbook), ["B", "C", "A"]);
    let scopes: Vec<_> = workbook.names().iter().map(|name| name.scope).collect();
    assert_eq!(scopes, [Some(2), Some(0), Some(1)]);
    apply(&mut workbook, &move_to("A", 0))?;
    assert_eq!(sheet_names(&workbook), ["A", "B", "C"]);
    let scopes: Vec<_> = workbook.names().iter().map(|name| name.scope).collect();
    assert_eq!(scopes, [Some(0), Some(1), Some(2)]);
    assert!(matches!(
        apply(&mut workbook, &move_to("Missing", 0)),
        Err(Error::NoSuchSheet(_))
    ));
    Ok(())
}

#[test]
fn hiding_sheets_keeps_last_shown() -> TestResult {
    let mut workbook = workbook_of_three()?;
    let hide = |sheet: &str| Operation::hide_sheet(sheet);
    for name in ["A", "B", "C"] {
        apply(&mut workbook, &hide(name))?;
    }
    let shown: Vec<bool> = workbook
        .sheets()
        .map(|view| view.visibility() == sheetrs_core::Visibility::Visible)
        .collect();
    assert_eq!(shown, [false, false, true]);
    apply(&mut workbook, &Operation::show_sheet("A"))?;
    assert_eq!(
        workbook.sheet("A").ok_or("no sheet")?.visibility(),
        sheetrs_core::Visibility::Visible
    );
    Ok(())
}

#[test]
fn the_order_and_visibility_of_sheets_survive_writing_xlsx() -> TestResult {
    let mut workbook = workbook_of_three()?;
    apply(
        &mut workbook,
        &Operation::MoveSheet {
            sheet: "A".to_owned(),
            position: 2,
        },
    )?;
    apply(
        &mut workbook,
        &Operation::AddSheet {
            name: "X".to_owned(),
            position: 1,
        },
    )?;
    apply(&mut workbook, &Operation::hide_sheet("B"))?;
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    bytes.set_position(0);
    let read = sheetrs_xlsx::read(bytes)?;
    assert_eq!(sheet_names(&read), ["B", "X", "C", "A"]);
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
    let to_values =
        || Operation::to_values("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 });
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
    )?;
    assert_eq!(
        cell(&workbook, 0, 0).ok_or("gone")?.value,
        Value::Number(3.0)
    );
    Ok(())
}

fn add_rows(first: u32, count: u32) -> Operation {
    Operation::add_rows("S1", first, count)
}

fn add_columns(first: u32, count: u32) -> Operation {
    Operation::add_columns("S1", first, count)
}

fn formula_in(workbook: &Workbook, row: u32, col: u32) -> Option<String> {
    formula_text(workbook, "S1", row, col)
}

#[test]
fn inserting_rows_moves_cells_formulas() -> TestResult {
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
    assert_eq!(formula_in(&workbook, 0, 1).as_deref(), Some("SUM(A1:A5)"));
    assert_eq!(formula_in(&workbook, 1, 1).as_deref(), Some("A5"));
    assert!(cell(&workbook, 2, 1).is_none());
    assert_eq!(formula_in(&workbook, 4, 1).as_deref(), Some("$A$5"));
    assert_eq!(formula_in(&workbook, 5, 1).as_deref(), Some("SUM(A:A)"));
    assert_eq!(formula_in(&workbook, 6, 1).as_deref(), Some("SUM(5:5)"));
    assert_eq!(formula_in(&workbook, 7, 1).as_deref(), Some("SUM(A1:A2)"));
    Ok(())
}

#[test]
fn inserting_columns_moves_cells_formulas() -> TestResult {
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
    assert_eq!(formula_in(&workbook, 1, 0).as_deref(), Some("SUM(A1:D1)"));
    assert_eq!(formula_in(&workbook, 1, 2).as_deref(), Some("C1"));
    assert_eq!(formula_in(&workbook, 1, 3).as_deref(), Some("SUM(A:D)"));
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
fn unrelated_local_range_not_recalculated() -> TestResult {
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
    assert!(
        workbook
            .sheet("S2")
            .and_then(|view| view.get(CellPos { row: 0, col: 0 }))
            .is_some_and(|view| !view.to_cell().stale),
        "a formula that does not read the sheet keeps its result"
    );
    Ok(())
}

#[test]
fn insertion_rewrites_other_sheets_names() -> TestResult {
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
        hidden: false,
    });
    apply(&mut workbook, &add_rows(2, 1))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("SUM('S1'!A1:A6)")
    );
    assert_eq!(
        formula_text(&workbook, "S2", 1, 0).as_deref(),
        Some("'S1'!A4")
    );
    assert_eq!(
        formula_text(&workbook, "S2", 2, 0).as_deref(),
        Some("SUM(S1!A:A)")
    );
    assert_eq!(formula_text(&workbook, "S2", 3, 0).as_deref(), Some("A3"));
    assert!(
        workbook
            .sheet("S2")
            .and_then(|view| view.get(CellPos { row: 2, col: 0 }))
            .is_some_and(|view| view.to_cell().stale),
        "a formula that reads a whole line of the sheet is calculated again"
    );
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

#[test]
fn oversized_insertion_refused() -> TestResult {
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
    for (operation, label) in [
        (add_rows(1, 0), "no rows"),
        (add_rows(1, 1), "a cell in the last row"),
        (add_rows(1_048_576, 1), "past the last row"),
        (add_rows(u32::MAX, 2), "a span that overflows"),
        (add_columns(1, 1), "a cell in the last column"),
        (add_columns(16_384, 1), "past the last column"),
        (add_columns(0, 0), "no columns"),
    ] {
        let result = apply(&mut workbook, &operation);
        let expected = match label {
            "no rows" | "no columns" => matches!(result, Err(Error::EmptyInsertion)),
            "a cell in the last row" | "a cell in the last column" => {
                matches!(result, Err(Error::InsertionPushesCellsOut))
            }
            _ => matches!(result, Err(Error::SpanBeyondSheet)),
        };
        assert!(expected, "{label}: {result:?}");
    }
    assert!(cell(&workbook, 2, 0).is_none());
    assert_eq!(formula_in(&workbook, 1, 1).as_deref(), Some("A1"));
    // With nothing in the last row an insertion at it keeps the rest.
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

#[test]
fn insertion_keeps_attributes_new_rows_take_above() -> TestResult {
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
    let result = apply(&mut workbook, &Operation::add_columns("Missing", 0, 1));
    assert!(matches!(result, Err(Error::NoSuchSheet(name)) if name == "Missing"));
}

#[test]
fn insertion_first_row_takes_nothing() -> TestResult {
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
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let rows: Vec<_> = view
        .row_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.clone()))
        .collect();
    assert_eq!(rows, vec![(2, 2, line(false, Some(30.0)))]);
    let styles: Vec<_> = view
        .styled_cells()
        .map(|(pos, style)| (pos.row, style))
        .collect();
    assert_eq!(styles, vec![(2, 5)]);
    assert_eq!(
        cell(&workbook, 2, 0).ok_or("no cell")?.value,
        Value::Number(1.0)
    );
    Ok(())
}

#[test]
fn inserted_columns_take_left_style() -> TestResult {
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
    assert_eq!(
        cell(&workbook, 0, 4).ok_or("no cell")?.value,
        Value::Number(2.0)
    );
    assert!(cell(&workbook, 0, 2).is_none());
    Ok(())
}

#[test]
fn attributes_off_sheet_dropped() -> TestResult {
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
    apply(&mut workbook, &add_rows(3, 1))?;
    apply(&mut workbook, &add_columns(1, 1))?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(view.row_attrs().count(), 0);
    assert_eq!(view.column_attrs().count(), 0);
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
        hidden: false,
    });
}

#[test]
fn a_copy_keeps_the_arrays_the_merged_areas_and_the_conditional_formats() -> TestResult {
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
        }],
    });
    builder.finish();
    apply(&mut workbook, &duplicate("A", Some("X"), 1))?;
    let original = workbook.sheet("A").ok_or("no sheet")?;
    let copy = workbook.sheet("X").ok_or("no copy")?;
    assert_eq!(
        copy.array_areas(),
        [(CellPos { row: 1, col: 0 }, CellPos { row: 3, col: 0 })]
    );
    assert_eq!(copy.array_areas(), original.array_areas());
    assert_eq!(
        copy.merged_areas(),
        [(CellPos { row: 4, col: 1 }, CellPos { row: 5, col: 2 })]
    );
    assert_eq!(copy.conditional_formats(), original.conditional_formats());
    assert_eq!(copy.conditional_formats().len(), 1);
    // The arrays of the copy move with the copy alone.
    apply(&mut workbook, &Operation::add_rows("X", 0, 2))?;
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

#[test]
fn sheet_copy_keeps_cells_formulas_rows() -> TestResult {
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
    assert_eq!(sheet_names(&workbook), ["A", "X", "S2", "Y"]);

    let copy = workbook.sheet("X").ok_or("no copy")?;
    assert_eq!(copy.visibility(), sheetrs_core::Visibility::Visible);
    assert_eq!(
        workbook.sheet("A").ok_or("no sheet")?.visibility(),
        sheetrs_core::Visibility::VeryHidden
    );
    assert_eq!(
        formula_text(&workbook, "X", 0, 1).as_deref(),
        Some("SUM(A1:A2)+A!A1"),
        "the formula keeps its text, so the reference by name is still to the original"
    );
    assert_eq!(copy.opaque(), None);
    let rows: Vec<_> = copy.row_attrs().collect();
    assert_eq!(rows, [(1, 1, &line(true, Some(30.0)))]);
    let columns: Vec<_> = copy.column_attrs().collect();
    assert_eq!(columns, [(2, 3, &line(false, Some(12.0)))]);
    assert_eq!(
        copy.styled_cells()
            .map(|(_, style)| style)
            .collect::<Vec<_>>(),
        [7]
    );

    // The shared formula of the copy reads as the one of the sheet.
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

#[test]
fn sheet_copy_takes_sheet_names() -> TestResult {
    let mut workbook = workbook_of_three()?;
    named(&mut workbook, "own", Some(1), "B!$A$1");
    named(&mut workbook, "other", Some(1), "C!$A$1");
    named(&mut workbook, "shadowed", Some(1), "B!$A$3");
    named(&mut workbook, "both", None, "B!$A$2");
    named(&mut workbook, "elsewhere", None, "A!$A$1");
    named(&mut workbook, "shadowed", None, "B!$A$4");
    named(&mut workbook, "of_c", Some(2), "B!$A$1");
    apply(&mut workbook, &duplicate("B", Some("X"), 1))?;
    assert_eq!(sheet_names(&workbook), ["A", "X", "B", "C"]);
    let sheets = sheet_names(&workbook);
    let mut found: Vec<(String, String, String)> = workbook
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
    let expected: Vec<(String, String, String)> = [
        ("", "both", "B!$A$2"),
        ("", "elsewhere", "A!$A$1"),
        ("", "shadowed", "B!$A$4"),
        ("B", "other", "C!$A$1"),
        ("B", "own", "B!$A$1"),
        ("B", "shadowed", "B!$A$3"),
        ("C", "of_c", "B!$A$1"),
        ("X", "both", "X!$A$2"),
        // C was at the place that is now B's.
        ("X", "other", "B!$A$1"),
        ("X", "own", "X!$A$1"),
        ("X", "shadowed", "X!$A$3"),
    ]
    .map(|(scope, name, expression)| (scope.to_owned(), name.to_owned(), expression.to_owned()))
    .into();
    assert_eq!(found, expected);
    Ok(())
}

#[test]
fn sheet_copy_takes_the_names_that_cover_the_sheet_and_the_names_that_read_them() -> TestResult {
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
    let expected: Vec<(String, String)> = [
        ("base", "X!$A$1"),
        ("cellname", "X!$A$2"),
        ("chain", "base"),
        ("mid", "A:C!$A$1"),
    ]
    .map(|(name, expression)| (name.to_owned(), expression.to_owned()))
    .into();
    assert_eq!(copies, expected);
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

#[test]
fn failed_copy_changes_nothing() -> TestResult {
    let mut workbook = workbook_of_three()?;
    named(&mut workbook, "n", Some(1), "B!$A$1");
    let before = workbook.fingerprint();
    for (sheet, name) in [
        ("B", Some("c")),
        ("B", Some("B")),
        ("B", Some("")),
        ("B", Some("a/b")),
        ("B", Some("'q")),
        ("B", Some("q'")),
        ("B", Some("a]b")),
        ("Missing", Some("Z")),
        ("Missing", None),
    ] {
        let result = apply(&mut workbook, &duplicate(sheet, name, 0));
        match (sheet, name) {
            ("Missing", _) => assert!(matches!(result, Err(Error::NoSuchSheet(_)))),
            (_, Some("c" | "B")) => assert!(matches!(result, Err(Error::SheetExists(_)))),
            _ => assert!(matches!(result, Err(Error::InvalidSheetName { .. }))),
        }
    }
    assert_eq!(sheet_names(&workbook), ["A", "B", "C"]);
    assert_eq!(workbook.fingerprint(), before);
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
    let to_values =
        || Operation::to_values("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 });
    sheetrs_ops::execute(
        &mut workbook,
        &[to_values(), duplicate("S1", Some("S2"), 1), to_values()],
        sheetrs_calc::Clock::Fixed(45_000.0),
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
    workbook
        .sheet("S1")
        .map(|view| {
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
        .unwrap_or_default()
}

fn columns_of(runs: &[(u32, u32)], hide: bool) -> Operation {
    let (sheet, runs) = ("S1".to_owned(), runs.to_vec());
    if hide {
        Operation::hide_columns(&sheet, &runs)
    } else {
        Operation::show_columns(&sheet, &runs)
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
fn columns_are_hidden_and_shown_in_any_workbook() -> TestResult {
    for mut workbook in [memory()?, framed_workbook()?, through_ods(&memory()?)?] {
        assert_eq!(cols_of(&workbook), []);
        apply(&mut workbook, &columns_of(&[(1, 2), (5, 1)], true))?;
        assert_eq!(cols_of(&workbook), [(1, 2, true, None), (5, 5, true, None)]);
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
fn columns_given_as_filtered_are_hidden_and_shown_as_any_hidden_column() -> TestResult {
    let mut workbook = framed_workbook()?;
    let filtered = LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    };
    workbook.replace_column_attrs(0, 1, 2, &filtered)?;
    assert_eq!(cols_of(&workbook), [(1, 2, true, None)]);
    apply(&mut workbook, &columns_of(&[(1, 2)], true))?;
    assert_eq!(cols_of(&workbook), [(1, 2, true, None)]);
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
    apply(&mut workbook, &columns_of(&[(1, 1)], true))?;
    assert_eq!(cols_of(&workbook), before);
    Ok(())
}

#[test]
fn hidden_columns_follow_insertions_deletions() -> TestResult {
    let mut workbook = framed_workbook()?;
    apply(&mut workbook, &columns_of(&[(1, 2)], true))?;
    let add = |first, count| Operation::add_columns("S1", first, count);
    let delete = |first, count| Operation::delete_columns("S1", first, count);
    apply(&mut workbook, &add(2, 1))?;
    assert_eq!(cols_of(&workbook), [(1, 3, true, None)]);
    apply(&mut workbook, &add(4, 1))?;
    assert_eq!(cols_of(&workbook), [(1, 3, true, None)]);
    apply(&mut workbook, &delete(0, 1))?;
    assert_eq!(cols_of(&workbook), [(0, 2, true, None)]);
    apply(&mut workbook, &delete(0, 3))?;
    assert_eq!(cols_of(&workbook), []);
    Ok(())
}

#[test]
fn hiding_keeps_widths_showing_rejoins() -> TestResult {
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
        apply(&mut workbook, &columns_of(&[(2, 4)], false))?;
        assert_eq!(cols_of(&workbook), [(0, 3, false, width)]);
    }
    Ok(())
}

#[test]
fn outside_sheet_columns_refused() -> TestResult {
    let mut workbook = framed_workbook()?;
    apply(&mut workbook, &columns_of(&[(1, 1)], true))?;
    let before = cols_of(&workbook);
    assert!(matches!(
        apply(&mut workbook, &columns_of(&[(2, 1), (16_383, 2)], true)),
        Err(Error::SpanBeyondSheet)
    ));
    assert_eq!(cols_of(&workbook), before);
    apply(&mut workbook, &columns_of(&[(16_383, 1)], true))?;
    assert!(cols_of(&workbook).contains(&(16_383, 16_383, true, None)));
    assert!(matches!(
        apply(&mut workbook, &Operation::show_columns("X", &[(0, 1)])),
        Err(Error::NoSuchSheet(_))
    ));
    Ok(())
}

#[test]
fn hiding_columns_changes_no_formula_or_mark() -> TestResult {
    let mut workbook = framed_workbook()?;
    let to_values =
        || Operation::to_values("S1", CellPos { row: 0, col: 7 }, CellPos { row: 0, col: 7 });
    let cells = |workbook: &Workbook| {
        workbook
            .sheet("S1")
            .map(|view| {
                view.cells()
                    .map(|(pos, cell)| (pos, cell.to_cell()))
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default()
    };
    let before = cells(&workbook);
    sheetrs_ops::execute(
        &mut workbook,
        &[columns_of(&[(0, 3)], true), to_values()],
        sheetrs_calc::Clock::Fixed(45_000.0),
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

#[test]
fn hiding_lines_changes_ods_output() -> TestResult {
    let mut workbook = through_ods(&{
        let mut book = Workbook::new();
        put(&mut book, &[(0, 0, Value::Number(1.0), None, false)])?;
        book
    })?;
    apply(&mut workbook, &columns_of(&[(1, 1)], true))?;
    apply(&mut workbook, &Operation::hide_rows("S1", &[(2, 2)]))?;
    let written = through_ods(&workbook)?;
    assert_eq!(cols_of(&written), [(1, 1, true, None)]);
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

#[test]
fn filtered_rows_write_filtered_hidden() -> TestResult {
    use LineVisibility::{Filtered, Hidden};
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    workbook.replace_row_attrs(0, 1, 2, &filtered_line())?;
    apply(&mut workbook, &Operation::hide_rows("S1", &[(2, 2)]))?;
    // The hiding leaves the filtered row 3 as it was and hides the row 4 by hand.
    let expected = [(1, 2, Filtered), (3, 3, Hidden)];
    assert_eq!(visibilities_of_s1(&workbook)?, expected);
    assert_eq!(visibilities_of_s1(&through_ods(&workbook)?)?, expected);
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
        sheetrs_ops::apply_in(workbook, operation, clipboard)?;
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
    workbook
        .sheet(sheet)
        .map(|view| {
            view.styled_cells()
                .map(|(pos, style)| (pos.row, pos.col, style))
                .collect()
        })
        .unwrap_or_default()
}

fn name_expression(workbook: &Workbook, name: &str) -> Option<String> {
    workbook
        .names()
        .iter()
        .find(|found| found.name == name)
        .map(|found| found.expression.clone())
}

#[test]
fn copy_formulas_read_new_place() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(rect("S1", (0, 0), (1, 2))), paste(cell_at("S1", 5, 0))],
    )?;
    assert_eq!(held(&workbook, "S1", 5, 0), (Value::Number(1.0), None));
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
    // The source stays as it was, and so does what reads it.
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 0).as_deref(),
        Some("A1+B1")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 4).as_deref(),
        Some("SUM(A1:B2)")
    );
    assert_eq!(styled(&workbook, "S1"), vec![(0, 0, 7), (5, 0, 7)]);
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

#[test]
fn paste_replaces_cells_styles() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    // Copy A2:A1 over A7:A8, then an area of empty cells over A1:B1, which hold a value, a style
    // and a formatted text.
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
    assert_eq!(
        clip_formula(&workbook, "S1", 7, 0).as_deref(),
        Some("A7+B7")
    );
    assert_eq!(held(&workbook, "S1", 0, 0), (Value::Empty, None));
    assert_eq!(held(&workbook, "S1", 0, 1), (Value::Empty, None));
    assert_eq!(styled(&workbook, "S1"), vec![(6, 0, 7)]);
    assert!(
        workbook
            .sheet("S1")
            .and_then(|view| view.rich_text(CellPos { row: 0, col: 1 }))
            .is_none()
    );
    Ok(())
}

#[test]
fn cut_empties_cells_readers_follow_paste() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 2)))],
    )?;
    assert_eq!(held(&workbook, "S1", 0, 0), (Value::Empty, None));
    assert_eq!(held(&workbook, "S1", 1, 0), (Value::Empty, None));
    assert_eq!(styled(&workbook, "S1"), Vec::new());
    assert!(
        workbook
            .sheet("S1")
            .and_then(|view| view.rich_text(CellPos { row: 0, col: 1 }))
            .is_none()
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A1+B1")
    );
    run(&mut workbook, &clipboard, &[paste(cell_at("S1", 5, 0))])?;
    // What reads the cells follows them; what reads some of them or other cells does not.
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A6+B6")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 4).as_deref(),
        Some("SUM(A6:B7)")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 2, 4).as_deref(),
        Some("SUM(A1:A9)")
    );
    assert_eq!(clip_formula(&workbook, "S1", 3, 4).as_deref(), Some("C7"));
    assert_eq!(
        clip_formula(&workbook, "S1", 4, 4).as_deref(),
        Some("S2!A1+5")
    );
    assert_eq!(
        clip_formula(&workbook, "S2", 0, 1).as_deref(),
        Some("'S1'!A6+'S1'!C7")
    );
    // The cells that moved read the cells that moved and keep the references outside.
    assert_eq!(
        clip_formula(&workbook, "S1", 6, 0).as_deref(),
        Some("A6+B6")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 6, 1).as_deref(),
        Some("$A$6+B6")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 6, 2).as_deref(),
        Some("'S2'!A1+1")
    );
    assert_eq!(styled(&workbook, "S1"), vec![(5, 0, 7)]);
    assert_eq!(
        name_expression(&workbook, "block").as_deref(),
        Some("'S1'!$A$6:$B$7")
    );
    assert_eq!(
        name_expression(&workbook, "part").as_deref(),
        Some("S1!$A$1:$D$1")
    );
    Ok(())
}

#[test]
fn second_cut_paste_copies() -> TestResult {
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
    assert_eq!(
        clip_formula(&workbook, "S1", 12, 0).as_deref(),
        Some("A12+B12")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 12, 1).as_deref(),
        Some("$A$1+B12")
    );
    assert_eq!(held(&workbook, "S1", 11, 0), (Value::Number(1.0), None));
    // What reads the cells followed them once, at the first paste.
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("A6+B6")
    );
    Ok(())
}

#[test]
fn cut_other_sheet_names_sheet() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 2))), paste(cell_at("S2", 4, 1))],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 4).as_deref(),
        Some("'S2'!B5+'S2'!C5")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 4).as_deref(),
        Some("SUM('S2'!B5:C6)")
    );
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
    assert_eq!(styled(&workbook, "S2"), vec![(4, 1, 7)]);
    Ok(())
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
fn a_cut_onto_its_own_place_or_over_itself_is_handled_as_the_office_handles_it() -> TestResult {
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

#[test]
fn formula_keeps_reading_overwritten_cell() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[cut(cell_at("S1", 0, 0)), paste(cell_at("S1", 0, 1))],
    )?;
    assert_eq!(held(&workbook, "S1", 0, 1), (Value::Number(1.0), None));
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 0).as_deref(),
        Some("B1+B1")
    );
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 4).as_deref(),
        Some("SUM(A1:B2)")
    );
    Ok(())
}

#[test]
fn a_paste_of_whole_lines_takes_its_first_cell() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    let row: sheetrs_ops::Reference = sheetrs_ops::RowsRef {
        sheet: "S1".to_owned(),
        first: 0,
        count: 1,
    }
    .into();
    run(
        &mut workbook,
        &clipboard,
        &[copy(row), paste(cell_at("S1", 9, 0))],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 9, 4).as_deref(),
        Some("A10+B10")
    );
    let refused = run(&mut workbook, &clipboard, &[paste(cell_at("S1", 12, 1))]);
    assert!(matches!(refused, Err(Error::PasteOutOfRange)));
    assert_eq!(held(&workbook, "S1", 12, 1), (Value::Empty, None));
    let column: sheetrs_ops::Reference = sheetrs_ops::ColumnsRef {
        sheet: "S1".to_owned(),
        first: 0,
        count: 1,
    }
    .into();
    run(
        &mut workbook,
        &clipboard,
        &[copy(column), paste(cell_at("S1", 0, 9))],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 1, 9).as_deref(),
        Some("J1+K1")
    );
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
    run(&mut workbook, &clipboard, &[copy(cell_at("S1", 0, 0))])?;
    assert!(!clipboard.is_empty());
    Ok(())
}

#[test]
fn missing_target_refused_clipboard_kept() -> TestResult {
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(&mut workbook, &clipboard, &[copy(cell_at("S1", 0, 0))])?;
    let name: sheetrs_ops::Reference = sheetrs_ops::NameRef {
        name: "block".to_owned(),
        sheet: None,
    }
    .into();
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
    workbook
        .sheet("S1")
        .map(|view| {
            view.array_areas()
                .iter()
                .map(|(a, b)| ((a.row, a.col), (b.row, b.col)))
                .collect()
        })
        .unwrap_or_default()
}

#[test]
fn array_copy_cut_take_whole_area() -> TestResult {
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
    run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 0), (1, 1))), paste(cell_at("S1", 3, 0))],
    )?;
    assert_eq!(areas(&workbook), vec![((0, 3), (1, 4)), ((3, 0), (4, 1))]);
    assert_eq!(
        clip_formula(&workbook, "S1", 3, 0).as_deref(),
        Some("A5:A6*2")
    );
    // A copy takes the whole of an array whose first cell it holds, and leaves out the cells of
    // an array that it cuts; a cut that cuts an array is refused.
    run(
        &mut workbook,
        &clipboard,
        &[copy(rect("S1", (0, 3), (0, 3))), paste(cell_at("S1", 8, 0))],
    )?;
    assert_eq!(areas(&workbook).last().copied(), Some(((8, 0), (9, 1))));
    run(
        &mut workbook,
        &clipboard,
        &[
            copy(rect("S1", (1, 3), (1, 4))),
            paste(cell_at("S1", 12, 0)),
        ],
    )?;
    assert_eq!(areas(&workbook).len(), 3);
    assert_eq!(held(&workbook, "S1", 12, 0), (Value::Empty, None));
    let refused = run(
        &mut workbook,
        &clipboard,
        &[cut(rect("S1", (0, 3), (0, 3)))],
    );
    assert!(matches!(refused, Err(Error::ArrayFormula)));
    assert_eq!(areas(&workbook).len(), 3);
    Ok(())
}

#[test]
fn paste_over_array_part_refused() -> TestResult {
    let mut workbook = array_with_source_values()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[copy(rect("S1", (0, 6), (1, 6)))],
    )?;
    let before = workbook.fingerprint();
    let refused = run(&mut workbook, &clipboard, &[paste(cell_at("S1", 0, 1))]);
    assert!(matches!(refused, Err(Error::ArrayFormula)));
    assert_eq!(workbook.fingerprint(), before);
    assert_eq!(
        clip_formula(&workbook, "S1", 0, 1).as_deref(),
        Some("A5:A6*2")
    );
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
fn shared_formulas_copy_cut_expanded() -> TestResult {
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
        Operation::to_values("S1", CellPos { row: 5, col: 0 }, CellPos { row: 6, col: 1 }),
    ];
    sheetrs_ops::execute_with(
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
fn global_clipboard_handles_share_contents() -> TestResult {
    let mut workbook = clip_book()?;
    let mut other = one_sheet(&[])?;
    let first = Clipboard::global();
    let second = Clipboard::global();
    let own = Clipboard::new();
    run(&mut workbook, &first, &[copy(cell_at("S1", 0, 1))])?;
    assert!(!second.is_empty());
    assert!(own.is_empty());
    // `apply` uses the global clipboard too.
    apply(&mut other, &paste(cell_at("S1", 3, 3)))?;
    assert_eq!(held(&other, "S1", 3, 3).0, Value::Number(2.0));
    Ok(())
}

#[test]
fn copy_into_another_workbook_rereads_references() -> TestResult {
    let mut source = clip_book()?;
    let mut other = one_sheet(&[(0, 0, Value::Number(500.0), None)])?;
    let clipboard = Clipboard::new();
    run(&mut source, &clipboard, &[copy(rect("S1", (0, 0), (1, 1)))])?;
    run(&mut other, &clipboard, &[paste(cell_at("S1", 9, 0))])?;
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
    // The formatted text goes along; the style does not, as the other workbook does not number
    // its styles as the source does.
    assert_eq!(
        other
            .sheet("S1")
            .and_then(|view| view.rich_text(CellPos { row: 9, col: 1 })),
        Some(("2", "<r>2</r>"))
    );
    assert_eq!(styled(&other, "S1"), Vec::<(u32, u32, u32)>::new());
    assert_eq!(held(&other, "S1", 0, 0).0, Value::Number(500.0));
    // The source is as it was.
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

#[test]
fn cut_into_another_workbook_leaves_source() -> TestResult {
    let mut source = clip_book()?;
    let mut other = one_sheet(&[])?;
    let clipboard = Clipboard::new();
    run(&mut source, &clipboard, &[cut(rect("S1", (0, 0), (1, 1)))])?;
    run(&mut other, &clipboard, &[paste(cell_at("S1", 9, 0))])?;
    assert_eq!(held(&other, "S1", 9, 1), (Value::Number(2.0), None));
    assert_eq!(
        clip_formula(&other, "S1", 10, 1).as_deref(),
        Some("$A$10+B10")
    );
    // The cells of the source are empty and what read them still reads them.
    assert_eq!(held(&source, "S1", 0, 0), (Value::Empty, None));
    assert_eq!(clip_formula(&source, "S1", 0, 4).as_deref(), Some("A1+B1"));
    assert_eq!(
        clip_formula(&source, "S1", 1, 4).as_deref(),
        Some("SUM(A1:B2)")
    );
    // The first paste used the cut: a paste into the source is a copy of the cells as they were
    // cut, and nothing that read them follows.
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
        &[
            Operation::delete_rows("S1", 0, 2),
            Operation::hide_sheet("S2"),
        ],
    )?;
    drop(source);
    run(&mut other, &clipboard, &[paste(cell_at("S1", 3, 3))])?;
    assert_eq!(held(&other, "S1", 3, 3), (Value::Number(1.0), None));
    assert_eq!(clip_formula(&other, "S1", 4, 4).as_deref(), Some("$D$4+E4"));
    Ok(())
}

#[test]
fn another_workbook_refuses_sheet_or_name_reads() -> TestResult {
    let mut source = clip_book()?;
    let mut other = one_sheet(&[(0, 0, Value::Number(500.0), None)])?;
    let clipboard = Clipboard::new();
    // `S2!A1+1` is in the block and names a sheet that is not the one of the block.
    run(&mut source, &clipboard, &[cut(rect("S1", (0, 0), (1, 2)))])?;
    let refused = run(&mut other, &clipboard, &[paste(cell_at("S1", 9, 0))]);
    assert!(matches!(refused, Err(Error::ExternalReference)));
    assert_eq!(held(&other, "S1", 9, 0), (Value::Empty, None));
    assert_eq!(held(&other, "S1", 0, 0), (Value::Number(500.0), None));
    // The cut is still pending: the paste in the workbook it came from follows.
    assert!(!clipboard.is_empty());
    run(&mut source, &clipboard, &[paste(cell_at("S1", 5, 0))])?;
    assert_eq!(clip_formula(&source, "S1", 0, 4).as_deref(), Some("A6+B6"));

    // A name that the other workbook defines is kept, one it lacks is refused.
    let mut named = one_sheet(&[
        (0, 0, Value::Number(1.0), None),
        (0, 1, Value::Number(3.0), Some("total+1")),
    ])?;
    define(&mut named, "total", "S1!$A$1");
    let with_name = Clipboard::new();
    run(&mut named, &with_name, &[copy(rect("S1", (0, 1), (0, 1)))])?;
    let mut has = one_sheet(&[])?;
    define(&mut has, "total", "S1!$A$9");
    run(&mut has, &with_name, &[paste(cell_at("S1", 2, 0))])?;
    assert_eq!(clip_formula(&has, "S1", 2, 0).as_deref(), Some("total+1"));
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

#[test]
fn cut_after_a_sheet_move_arrives_intact() -> TestResult {
    {
        let change = Operation::MoveSheet {
            sheet: "S1".to_owned(),
            position: 1,
        };
        let mut workbook = clip_book()?;
        let clipboard = Clipboard::new();
        run(
            &mut workbook,
            &clipboard,
            &[cut(rect("S1", (0, 0), (1, 1)))],
        )?;
        run(&mut workbook, &clipboard, &[change])?;
        let before: Vec<_> = (0..6)
            .map(|row| clip_formula(&workbook, "S1", row, 4))
            .collect();
        run(&mut workbook, &clipboard, &[paste(cell_at("S1", 10, 0))])?;
        let after: Vec<_> = (0..6)
            .map(|row| clip_formula(&workbook, "S1", row, 4))
            .collect();
        assert_eq!(before, after);
        assert_eq!(held(&workbook, "S1", 10, 1), (Value::Number(2.0), None));
        assert_eq!(
            clip_formula(&workbook, "S1", 11, 0).as_deref(),
            Some("A11+B11")
        );
        assert_eq!(
            clip_formula(&workbook, "S1", 11, 1).as_deref(),
            Some("$A$11+B11")
        );
    }
    Ok(())
}

#[test]
fn cut_after_change_keeps_outside_reads_styles() -> TestResult {
    // A1:C2 holds a style, a formatted text and a formula that reads another sheet.
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(rect("S1", (0, 0), (1, 2))),
            Operation::add_rows("S1", 0, 1),
            paste(cell_at("S2", 10, 0)),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S2", 11, 2).as_deref(),
        Some("'S2'!A1+1")
    );
    assert_eq!(styled(&workbook, "S2"), vec![(10, 0, 7)]);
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
            Operation::add_rows("S1", 0, 1),
            paste(cell_at("S1", 10, 6)),
            paste(cell_at("S2", 10, 6)),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S1", 10, 6).as_deref(),
        Some("A1+B1")
    );
    // A second paste is a copy; the first one, in another sheet, would name the sheet.
    assert_eq!(
        clip_formula(&workbook, "S2", 10, 6).as_deref(),
        Some("C11+D11")
    );
    let mut workbook = clip_book()?;
    let clipboard = Clipboard::new();
    run(
        &mut workbook,
        &clipboard,
        &[
            cut(cell_at("S1", 0, 4)),
            Operation::add_rows("S1", 0, 1),
            paste(cell_at("S2", 10, 6)),
        ],
    )?;
    assert_eq!(
        clip_formula(&workbook, "S2", 10, 6).as_deref(),
        Some("'S1'!A1+'S1'!B1")
    );
    Ok(())
}

#[test]
fn plan_cut_follows_after_calculation_or_find() -> TestResult {
    let now = sheetrs_calc::Clock::Fixed(45_000.0);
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
    for between in [Operation::Calculate { now }, find] {
        let mut workbook = clip_book()?;
        sheetrs_ops::execute_with(
            &mut workbook,
            &[
                cut(rect("S1", (0, 0), (1, 1))),
                between,
                paste(cell_at("S1", 10, 0)),
            ],
            now,
            &Clipboard::new(),
        )?;
        assert_eq!(
            clip_formula(&workbook, "S1", 0, 4).as_deref(),
            Some("A11+B11")
        );
    }
    Ok(())
}

#[test]
fn only_formula_changes_stop_cut_follow() -> TestResult {
    // Values written or emptied in cells without a formula do not stop it.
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
    // A formula that becomes a value does.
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
            Operation::to_values("S1", CellPos { row: 4, col: 4 }, CellPos { row: 4, col: 4 }),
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

#[test]
fn renaming_sheet_rewrites_references() -> TestResult {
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
    apply(&mut workbook, &rename_sheet("S1", "My Sheet"))?;
    assert_eq!(sheet_names(&workbook), ["My Sheet", "S2", "S3"]);
    let read = |sheet: &str, col: u32| formula_text(&workbook, sheet, 0, col);
    assert_eq!(read("S2", 0).as_deref(), Some("'My Sheet'!A1+1"));
    assert_eq!(read("S2", 1).as_deref(), Some("SUM('My Sheet'!A1:B3)"));
    assert_eq!(read("S2", 2).as_deref(), Some("SUM('My Sheet:S3'!A1)"));
    assert_eq!(read("S2", 3).as_deref(), Some("'My Sheet'!A1"));
    assert_eq!(
        read("S2", 4).as_deref(),
        Some("INDIRECT(\"S1!A1\")"),
        "the text of INDIRECT is not a reference"
    );
    assert_eq!(read("S2", 5).as_deref(), Some("'S3'!A1+'My Sheet'!A1"));
    assert_eq!(read("S3", 0).as_deref(), Some("'S2'!A1*'My Sheet'!A1"));
    assert_eq!(
        expression_of(&workbook, "G", None).as_deref(),
        Some("'My Sheet'!$A$1:$A$3")
    );
    assert_eq!(
        expression_of(&workbook, "L", Some(0)).as_deref(),
        Some("'My Sheet'!$B$1"),
        "the name keeps its sheet"
    );
    assert_eq!(
        expression_of(&workbook, "M", Some(1)).as_deref(),
        Some("'My Sheet'!$C$1+'S3'!$A$1")
    );
    // A name with an apostrophe is quoted by doubling it, and a name that needs no quotes has none.
    apply(&mut workbook, &rename_sheet("My Sheet", "O'Brien"))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("'O''Brien'!A1+1")
    );
    assert_eq!(
        formula_text(&workbook, "S2", 0, 2).as_deref(),
        Some("SUM('O''Brien:S3'!A1)"),
        "a range of sheets quotes the apostrophe too"
    );
    apply(&mut workbook, &rename_sheet("O'Brien", "Plain"))?;
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("Plain!A1+1")
    );
    Ok(())
}

#[test]
fn renaming_sheet_keeps_marks() -> TestResult {
    let mut workbook = book(&[
        ("S1", &[(0, 0, Value::Number(1.0), None, false)]),
        (
            "S2",
            &[
                (0, 0, Value::Number(9.0), Some("S1!A1"), false),
                (0, 1, Value::Number(8.0), Some("S1!A1+1"), true),
                (0, 2, Value::Number(7.0), Some("1+1"), false),
            ],
        ),
    ])?;
    apply(&mut workbook, &rename_sheet("S1", "R"))?;
    assert_eq!(stale_of(&workbook, "S2", 0, 0), Some(false));
    assert_eq!(stale_of(&workbook, "S2", 0, 1), Some(true));
    assert_eq!(stale_of(&workbook, "S2", 0, 2), Some(false));
    assert_eq!(
        cell_in(&workbook, "S2", 0, 0)?.value,
        Value::Number(9.0),
        "the cached result stays"
    );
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

/// A sheet is found by the name that the office takes for its own, and a second sheet cannot take it.
#[test]
fn a_sheet_is_found_as_the_office_finds_it() {
    for (kind, name, other, yes) in name_probes() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder(name).finish();
        if kind == "match" {
            let result = apply(&mut workbook, &rename_sheet(other, "Zz"));
            assert_eq!(
                result.is_ok(),
                yes,
                "{name:?} found by {other:?}: {result:?}"
            );
            if !yes {
                assert!(matches!(result, Err(Error::NoSuchSheet(_))), "{result:?}");
            }
        } else {
            workbook.sheet_builder("Second").finish();
            let result = apply(&mut workbook, &rename_sheet("Second", other));
            assert_eq!(
                result.is_ok(),
                yes,
                "{name:?} taken by {other:?}: {result:?}"
            );
            if !yes {
                assert!(matches!(result, Err(Error::SheetExists(_))), "{result:?}");
            }
        }
    }
}

/// A defined name is found, to rename and to delete, by the name that the office takes for its own, and a second one
/// cannot take it.
#[test]
fn a_defined_name_is_found_as_the_office_finds_it() -> TestResult {
    let target = |name: &str| sheetrs_ops::NameRef {
        name: name.to_owned(),
        sheet: None,
    };
    for (kind, name, other, yes) in name_probes() {
        let mut workbook = Workbook::new();
        put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
        workbook.define_name(name_of(name, None));
        if kind == "match" {
            let mut renaming = workbook.clone();
            let renamed = apply(&mut renaming, &rename_name(other, None, "Zz"));
            assert_eq!(
                renamed.is_ok(),
                yes,
                "{name:?} found by {other:?}: {renamed:?}"
            );
            let deleted = apply(&mut workbook, &Operation::delete_name(target(other)));
            assert_eq!(
                deleted.is_ok(),
                yes,
                "{name:?} found by {other:?}: {deleted:?}"
            );
        } else {
            workbook.define_name(name_of("Second", None));
            let result = apply(&mut workbook, &rename_name("Second", None, other));
            // A character that a defined name cannot hold is refused before the names are compared.
            if matches!(result, Err(Error::InvalidName { .. })) {
                continue;
            }
            assert_eq!(
                result.is_ok(),
                yes,
                "{name:?} taken by {other:?}: {result:?}"
            );
            if !yes {
                assert!(matches!(result, Err(Error::NameExists(_))), "{result:?}");
            }
        }
    }
    Ok(())
}

#[test]
fn unrenamable_sheet_refused_untouched() -> TestResult {
    let mut workbook = book(&[
        ("S1", &[(0, 0, Value::Number(1.0), None, false)]),
        ("S2", &[(0, 0, Value::Number(2.0), Some("S1!A1"), false)]),
    ])?;
    let before = workbook.fingerprint();
    for (sheet, name) in [
        ("S1", "s2"),
        ("S1", "S2"),
        ("S1", ""),
        ("S1", "a/b"),
        ("S1", "a[b"),
        ("S1", "a]b"),
        ("S1", "a:b"),
        ("S1", "a?b"),
        ("S1", "a*b"),
        ("S1", "a\\b"),
        ("S1", "'q"),
        ("S1", "q'"),
        ("Missing", "Z"),
    ] {
        let result = apply(&mut workbook, &rename_sheet(sheet, name));
        match (sheet, name) {
            ("Missing", _) => assert!(matches!(result, Err(Error::NoSuchSheet(_)))),
            (_, "s2" | "S2") => assert!(matches!(result, Err(Error::SheetExists(_)))),
            _ => assert!(
                matches!(result, Err(Error::InvalidSheetName { .. })),
                "{name:?}"
            ),
        }
    }
    assert_eq!(workbook.fingerprint(), before);
    // The same name, and a name that differs from its own only in case, are accepted.
    apply(&mut workbook, &rename_sheet("S1", "S1"))?;
    assert_eq!(workbook.fingerprint(), before);
    apply(&mut workbook, &rename_sheet("S1", "s1"))?;
    assert_eq!(sheet_names(&workbook), ["s1", "S2"]);
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("'s1'!A1")
    );
    apply(&mut workbook, &rename_sheet("s1", "O'Brien"))?;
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

#[test]
fn renaming_sheet_rewrites_package_xml() -> TestResult {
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
    let mut package = workbook.opaque().ok_or("no package")?.clone();
    package.defined_names.push(
        r#"<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">S1!$A$1:$B$3</definedName>"#
            .to_owned(),
    );
    workbook.set_opaque(package);
    apply(&mut workbook, &rename_sheet("S1", "New 1"))?;
    let tail = workbook
        .sheet("S2")
        .and_then(|view| view.opaque())
        .map(|opaque| String::from_utf8_lossy(&opaque.frame.tail).into_owned())
        .ok_or("no part")?;
    assert!(
        tail.contains("<formula>'New 1'!$A$1&gt;0</formula>"),
        "{tail}"
    );
    assert!(tail.contains("<formula1>'New 1'!$A$1:$A$3</formula1>"));
    assert!(
        tail.contains(r#"location="S1!A1""#),
        "the location of a hyperlink is text that is not rewritten"
    );
    let kept = &workbook.opaque().ok_or("no package")?.defined_names;
    assert_eq!(
        kept,
        &[
            r#"<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'New 1'!$A$1:$B$3</definedName>"#
        ]
    );
    // Written and read again, the sheet has its new name in the list of sheets and in the cells.
    let read = through_xlsx(&workbook)?;
    assert_eq!(sheet_names(&read), ["New 1", "S2"]);
    assert_eq!(
        formula_text(&read, "S2", 0, 0).as_deref(),
        Some("'New 1'!A1")
    );
    Ok(())
}

#[test]
fn cut_moves_the_references_of_the_package_xml() -> TestResult {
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
    let tail = |sheet: &str| {
        workbook
            .sheet(sheet)
            .and_then(|view| view.opaque())
            .map(|opaque| String::from_utf8_lossy(&opaque.frame.tail).into_owned())
            .ok_or("no part")
    };
    let first = tail("S1")?;
    assert!(
        first.contains("<formula>'S1'!$A$11&gt;B12</formula>"),
        "{first}"
    );
    assert!(
        first.contains("<formula1>'S1'!$A$11:$B$12</formula1>"),
        "{first}"
    );
    let second = tail("S2")?;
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

#[test]
fn cut_follows_after_sheet_rename() -> TestResult {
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
    assert_eq!(
        clip_formula(&workbook, "R1", 0, 4).as_deref(),
        Some("A11+B11"),
        "the formulas that read the cells follow them"
    );
    assert_eq!(
        clip_formula(&workbook, "R2", 0, 1).as_deref(),
        Some("'R1'!A11+'R1'!C2"),
        "a formula of another sheet follows the cells and names the renamed sheet"
    );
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
        Some("'R2'!E6+1"),
        "a copy that read S2 reads it by the name it has now"
    );
    Ok(())
}

#[test]
fn renaming_name_rewrites_only_names() -> TestResult {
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
    assert_eq!(workbook.names()[0].name, "H", "the name keeps its place");
    assert_eq!(workbook.names()[1].expression, "H+1");
    assert_eq!(formula_text(&workbook, "S1", 0, 1).as_deref(), Some("G"));
    assert_eq!(formula_text(&workbook, "S2", 0, 0).as_deref(), Some("g+1"));
    // The formulas that read a defined name are calculated again, and the others are not.
    assert_eq!(stale_of(&workbook, "S1", 0, 1), Some(true));
    assert_eq!(stale_of(&workbook, "S1", 0, 2), Some(true));
    assert_eq!(stale_of(&workbook, "S2", 0, 0), Some(true));
    assert_eq!(stale_of(&workbook, "S1", 0, 3), Some(false));
    assert_eq!(stale_of(&workbook, "S1", 0, 4), Some(false));
    let options = sheetrs_calc::Options {
        now: sheetrs_calc::Clock::Fixed(45_000.0),
        all: false,
    };
    sheetrs_calc::recalculate(&mut workbook, options)?;
    assert_eq!(
        cell_in(&workbook, "S1", 0, 1)?.value,
        Value::Error(ErrorKind::Name),
        "a formula that read the old name reads a name that is not defined"
    );
    assert_eq!(cell_in(&workbook, "S1", 0, 2)?.value, Value::Number(4.0));
    // The name that the formulas used, defined again, is read by them again.
    named(&mut workbook, "G", None, "S1!$A$1+10");
    workbook.mark_formulas_stale();
    sheetrs_calc::recalculate(&mut workbook, options)?;
    assert_eq!(cell_in(&workbook, "S1", 0, 1)?.value, Value::Number(11.0));
    Ok(())
}

#[test]
fn names_that_read_names_follow_the_binding_of_the_names() -> TestResult {
    let build = || -> Result<Workbook, Box<dyn std::error::Error>> {
        let mut workbook = book(&[("S1", &[]), ("S2", &[]), ("S3", &[])])?;
        named(&mut workbook, "L", None, "S1!$C$1");
        named(&mut workbook, "L", Some(0), "S1!$B$1");
        named(&mut workbook, "LLX", Some(0), "L*2");
        named(&mut workbook, "LG", None, "L*3");
        named(&mut workbook, "LTX", Some(1), "L*4");
        named(&mut workbook, "LH", Some(2), "L*5");
        Ok(workbook)
    };
    let all = |workbook: &Workbook| {
        ["LLX", "LG", "LTX", "LH"].map(|name| {
            workbook
                .names()
                .iter()
                .find(|found| found.name == name)
                .map(|found| found.expression.clone())
                .unwrap_or_default()
        })
    };
    let mut workbook = build()?;
    apply(&mut workbook, &rename_name("L", Some("S1"), "K"))?;
    assert_eq!(all(&workbook), ["K*2", "K*3", "L*4", "L*5"]);
    assert_eq!(
        expression_of(&workbook, "K", Some(0)).as_deref(),
        Some("S1!$B$1")
    );
    let mut workbook = build()?;
    apply(&mut workbook, &rename_name("L", None, "K"))?;
    assert_eq!(all(&workbook), ["L*2", "L*3", "K*4", "K*5"]);
    assert_eq!(
        expression_of(&workbook, "K", None).as_deref(),
        Some("S1!$C$1")
    );
    Ok(())
}

#[test]
fn unrenamable_name_refused_untouched() -> TestResult {
    let mut workbook = book(&[
        ("S1", &[(0, 0, Value::Number(1.0), Some("G"), false)]),
        ("S2", &[]),
    ])?;
    named(&mut workbook, "G", None, "S1!$A$1");
    named(&mut workbook, "N", None, "S1!$A$2");
    named(&mut workbook, "N", Some(1), "S1!$A$3");
    let before = workbook.fingerprint();
    for (name, sheet, new_name) in [
        ("G", None, "n"),
        ("G", None, "N"),
        ("G", None, ""),
        ("G", None, "1x"),
        ("G", None, "A1"),
        ("G", None, "R1C1"),
        ("G", None, "a b"),
        ("G", None, "a-b"),
        ("Missing", None, "X"),
        ("G", Some("S2"), "X"),
        ("G", Some("S9"), "X"),
    ] {
        let result = apply(&mut workbook, &rename_name(name, sheet, new_name));
        match (name, sheet, new_name) {
            (_, Some("S9"), _) => assert!(matches!(result, Err(Error::NoSuchSheet(_)))),
            ("Missing", _, _) | (_, Some(_), _) => {
                assert!(matches!(result, Err(Error::NoSuchName(_))));
            }
            (_, _, "n" | "N") => assert!(matches!(result, Err(Error::NameExists(_)))),
            _ => assert!(
                matches!(result, Err(Error::InvalidName { .. })),
                "{new_name:?}"
            ),
        }
    }
    assert_eq!(workbook.fingerprint(), before);
    // The name of another scope is not a duplicate, and a change of case is a rename.
    apply(&mut workbook, &rename_name("N", Some("S2"), "G"))?;
    apply(&mut workbook, &rename_name("G", None, "g"))?;
    assert_eq!(
        workbook
            .names()
            .iter()
            .map(|name| (name.name.as_str(), name.scope))
            .collect::<Vec<_>>(),
        [("g", None), ("N", None), ("G", Some(1))]
    );
    Ok(())
}

#[test]
fn plan_recalculates_after_name_rename() -> TestResult {
    let mut workbook = book(&[("S1", &[(0, 0, Value::Number(5.0), Some("G"), false)])])?;
    named(&mut workbook, "G", None, "1+1");
    let now = sheetrs_calc::Clock::Fixed(45_000.0);
    sheetrs_ops::execute_with(
        &mut workbook,
        &[
            rename_name("G", None, "H"),
            Operation::to_values("S1", CellPos { row: 0, col: 0 }, CellPos { row: 0, col: 0 }),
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

#[test]
fn xml_escaped_sheet_name_rewritten() -> TestResult {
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
    let mut package = workbook.opaque().ok_or("no package")?.clone();
    package.defined_names.push(
        r#"<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'R&amp;&lt;D&gt;'!$A$1:$B$3</definedName>"#
            .to_owned(),
    );
    workbook.set_opaque(package);
    apply(&mut workbook, &rename_sheet("R&<D>", "New"))?;
    let tail = workbook
        .sheet("S2")
        .and_then(|view| view.opaque())
        .map(|opaque| String::from_utf8_lossy(&opaque.frame.tail).into_owned())
        .ok_or("no part")?;
    assert!(tail.contains("<formula>New!$A$1&gt;0</formula>"), "{tail}");
    assert_eq!(
        workbook.opaque().ok_or("no package")?.defined_names,
        [
            r#"<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">New!$A$1:$B$3</definedName>"#
        ]
    );
    assert_eq!(
        formula_text(&workbook, "S2", 0, 0).as_deref(),
        Some("New!A1")
    );
    Ok(())
}

#[test]
fn undefined_name_reader_recalculates() -> TestResult {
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
    assert_eq!(stale_of(&workbook, "S1", 0, 1), Some(false));
    assert_eq!(formula_text(&workbook, "S1", 0, 0).as_deref(), Some("H"));
    Ok(())
}

#[test]
fn renaming_name_marks_shared() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    named(&mut workbook, "G", None, "S1!$A$1");
    let before = workbook.fingerprint();
    apply(&mut workbook, &rename_name("G", None, "H"))?;
    assert!(matches!(
        workbook
            .sheet("S2")
            .and_then(|view| view.get(CellPos { row: 19, col: 1 }))
            .and_then(|cell| cell.formula),
        Some(FormulaRef::Shared { .. })
    ));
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
        Operation::add_rows(&missing(), 0, 1),
        Operation::add_columns(&missing(), 0, 1),
        Operation::DuplicateSheet {
            sheet: missing(),
            name: None,
            position: 0,
        },
        Operation::hide_rows(&missing(), &runs()),
        Operation::show_rows(&missing(), &runs()),
        Operation::hide_columns(&missing(), &runs()),
        Operation::show_columns(&missing(), &runs()),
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
    // The oracle leaves the only sheet that is shown as it is, without an error.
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
        Operation::hide_rows("S1", &[(1_048_575, 2)]),
        Operation::show_rows("S1", &[(1_048_575, 2)]),
        Operation::hide_columns("S1", &[(16_383, 2)]),
        Operation::show_columns("S1", &[(16_383, 2)]),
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

#[test]
fn invalid_or_taken_sheet_name_gives_cause() -> TestResult {
    use sheetrs_ops::SheetNameFault;
    let mut workbook = book_with_a_name()?;
    let add_sheet = |name: &str| Operation::AddSheet {
        name: name.to_owned(),
        position: 0,
    };
    for (new_name, fault) in [
        ("", SheetNameFault::Empty),
        ("'x", SheetNameFault::EdgeApostrophe),
        ("x'", SheetNameFault::EdgeApostrophe),
        ("a/b", SheetNameFault::Character('/')),
        ("a]b", SheetNameFault::Character(']')),
    ] {
        let result = refused(&add_sheet(new_name), &mut workbook);
        assert!(
            matches!(result, Err(Error::InvalidSheetName { fault: found, .. }) if found == fault),
            "{new_name:?}"
        );
    }
    assert!(matches!(
        refused(&add_sheet("s1"), &mut workbook),
        Err(Error::SheetExists(_))
    ));
    let duplicate = Operation::DuplicateSheet {
        sheet: "S1".to_owned(),
        name: Some("a:b".to_owned()),
        position: 0,
    };
    assert!(matches!(
        refused(&duplicate, &mut workbook),
        Err(Error::InvalidSheetName {
            fault: SheetNameFault::Character(':'),
            ..
        })
    ));
    Ok(())
}

#[test]
fn invalid_taken_name_gives_cause() -> TestResult {
    use sheetrs_ops::NameFault;
    let mut workbook = book_with_a_name()?;
    let add_name = |name: &str| Operation::AddName {
        target: sheetrs_ops::NameRef {
            name: name.to_owned(),
            sheet: None,
        },
        expression: "1".to_owned(),
    };
    for (new_name, fault) in [
        ("", NameFault::Empty),
        ("1x", NameFault::Start('1')),
        ("?x", NameFault::Start('?')),
        ("a b", NameFault::Character(' ')),
        ("A1", NameFault::ReadsAsReference),
        ("R1C1", NameFault::ReadsAsReference),
        ("r", NameFault::ReadsAsReference),
    ] {
        let result = refused(&add_name(new_name), &mut workbook);
        assert!(
            matches!(result, Err(Error::InvalidName { fault: found, .. }) if found == fault),
            "{new_name:?}"
        );
    }
    assert!(matches!(
        refused(&add_name("TAKEN"), &mut workbook),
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
fn deleting_sheet_reads_ref_trims_runs() -> TestResult {
    let mut workbook = sheets_that_read_each_other()?;
    apply(&mut workbook, &delete_sheet("B"))?;
    assert_eq!(sheet_names(&workbook), ["A", "C", "D"]);
    let read = |col: u32| formula_text(&workbook, "A", 0, col);
    assert_eq!(read(0).as_deref(), Some("#REF!+C!A1"));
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
    assert_eq!(read(4).as_deref(), Some("SUM(#REF!)"));
    assert_eq!(read(5).as_deref(), Some("SUM(#REF!,D!A1)"));
    assert_eq!(
        read(6).as_deref(),
        Some("INDIRECT(\"B!A1\")"),
        "the text of INDIRECT is not a reference"
    );
    assert_eq!(
        read(7).as_deref(),
        Some("#REF!"),
        "found without regard to case"
    );
    assert_eq!(
        read(8).as_deref(),
        Some("SUM(D:A!A1)"),
        "a run that is written backwards"
    );
    assert_eq!(formula_text(&workbook, "C", 0, 0).as_deref(), Some("#REF!"));
    let expression = |name: &str, scope: Option<usize>| expression_of(&workbook, name, scope);
    assert_eq!(expression("Global", None).as_deref(), Some("#REF!"));
    assert_eq!(expression("Span", None).as_deref(), Some("C!$A$1"));
    assert_eq!(
        expression("OfB", Some(1)),
        None,
        "the names of the sheet go with it"
    );
    assert_eq!(
        expression("OfC", Some(1)).as_deref(),
        Some("#REF!+C!$A$1"),
        "the name of C is scoped to the index C has now"
    );
    assert_eq!(expression("Untouched", None).as_deref(), Some("C!$A$1"));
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
fn sheet_lookup_ignores_case() -> TestResult {
    let mut workbook = book(&[
        ("S1", &[(0, 0, Value::Number(1.0), None, false)]),
        ("S2", &[(0, 0, Value::Number(2.0), Some("S1!A1"), false)]),
    ])?;
    let before = workbook.fingerprint();
    assert!(matches!(
        apply(&mut workbook, &delete_sheet("Missing")),
        Err(Error::NoSuchSheet(name)) if name == "Missing"
    ));
    assert_eq!(workbook.fingerprint(), before);
    apply(&mut workbook, &delete_sheet("s1"))?;
    assert_eq!(sheet_names(&workbook), ["S2"]);
    let alone = workbook.fingerprint();
    assert!(matches!(
        apply(&mut workbook, &delete_sheet("S2")),
        Err(Error::LastSheet)
    ));
    assert!(matches!(
        apply(&mut workbook, &delete_sheet("Missing")),
        Err(Error::NoSuchSheet(_))
    ));
    assert_eq!(workbook.fingerprint(), alone);
    Ok(())
}

#[test]
fn deleting_sheet_marks_formulas_stale() -> TestResult {
    let mut workbook = book(&[
        ("S1", &[(0, 0, Value::Number(1.0), None, false)]),
        (
            "S2",
            &[
                (0, 0, Value::Number(9.0), Some("S1!A1"), false),
                (0, 1, Value::Number(7.0), Some("1+1"), false),
            ],
        ),
        ("S3", &[(0, 0, Value::Number(5.0), None, false)]),
    ])?;
    apply(&mut workbook, &delete_sheet("S3"))?;
    assert_eq!(stale_of(&workbook, "S2", 0, 0), Some(true));
    assert_eq!(stale_of(&workbook, "S2", 0, 1), Some(true));
    sheetrs_ops::execute_with(
        &mut workbook,
        &[delete_sheet("S1")],
        sheetrs_calc::Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    assert_eq!(
        cell_in(&workbook, "S2", 0, 0)?.value,
        Value::Error(ErrorKind::Ref)
    );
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

#[test]
fn deleted_sheet_loses_part() -> TestResult {
    let mut workbook = through_xlsx(&sheets_that_read_each_other()?)?;
    workbook.edit_sheet_opaque(2, |opaque| {
        opaque.frame.tail.extend_from_slice(
            br#"<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>B!$A$1&gt;0</formula></cfRule></conditionalFormatting>"#,
        );
    })?;
    let mut package = workbook.opaque().ok_or("no package")?.clone();
    package.defined_names.push(
        r#"<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">B!$A$1:$B$3</definedName>"#
            .to_owned(),
    );
    package.defined_names.push(
        r#"<definedName name="_xlnm._FilterDatabase" localSheetId="2" hidden="1">C!$A$1:$B$3</definedName>"#
            .to_owned(),
    );
    workbook.set_opaque(package);
    apply(&mut workbook, &delete_sheet("B"))?;
    let tail = workbook
        .sheet("C")
        .and_then(|view| view.opaque())
        .map(|opaque| String::from_utf8_lossy(&opaque.frame.tail).into_owned())
        .ok_or("no part")?;
    assert!(tail.contains("<formula>#REF!&gt;0</formula>"), "{tail}");
    let read = through_xlsx(&workbook)?;
    assert_eq!(
        read.opaque().ok_or("no package")?.defined_names,
        [
            r#"<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">C!$A$1:$B$3</definedName>"#
        ],
        "the name of C follows C and the one of B goes"
    );
    assert_eq!(sheet_names(&read), ["A", "C", "D"]);
    // `LibreOffice` reads the `#REF!` that the file holds alone as a name that is not found.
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
        Operation::hide_rows("S1", &[(1, 1)]),
        Operation::to_values("S1", CellPos { row: 0, col: 1 }, CellPos { row: 0, col: 1 }),
    ];
    sheetrs_ops::execute_with(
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
        sheetrs_ops::apply_in(&mut workbook, &operation, &clipboard)?;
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
#[test]
fn deletion_into_a_sheet_of_a_range_rewrites_as_the_office_does() -> TestResult {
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
            Operation::delete_rows(sheet, start, count)
        } else {
            Operation::delete_columns(sheet, start, count)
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
            if text != normalized(&formula.after)? || cell.value != shown {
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
