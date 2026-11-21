//! The operations on a workbook built in memory.

use sheetrs_core::{
    Cell, CellPos, ErrorKind, Formula, FormulaRef, SharedMember, Value, ValueRef, Workbook,
};
use sheetrs_ops::{Error, Operation, apply};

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

fn cell(workbook: &Workbook, row: u32, col: u32) -> Option<Cell> {
    workbook
        .sheet("S1")
        .and_then(|view| view.get(CellPos { row, col }))
        .map(|view| view.to_cell())
}

#[test]
fn a_formula_that_gives_an_error_becomes_an_empty_text() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Error(ErrorKind::DivZero), Some("1/0"), false)],
    )?;
    apply(
        &mut workbook,
        &Operation::ToValues {
            sheet: "S1".to_owned(),
            first: CellPos { row: 0, col: 0 },
            last: CellPos { row: 0, col: 0 },
        },
    )?;
    let converted = cell(&workbook, 0, 0).ok_or("no cell")?;
    assert_eq!(converted.value, Value::Text("".into()));
    assert_eq!(converted.formula, None);
    Ok(())
}

#[test]
fn a_formula_that_is_not_calculated_is_not_turned_into_a_value() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 0, Value::Number(1.0), Some("1+0"), true)],
    )?;
    let result = apply(
        &mut workbook,
        &Operation::ToValues {
            sheet: "S1".to_owned(),
            first: CellPos { row: 0, col: 0 },
            last: CellPos { row: 0, col: 0 },
        },
    );
    assert!(matches!(result, Err(Error::NotCalculated)));
    assert!(cell(&workbook, 0, 0).ok_or("no cell")?.formula.is_some());
    Ok(())
}

#[test]
fn a_sheet_that_is_not_there_is_reported() {
    let mut workbook = Workbook::new();
    let result = apply(
        &mut workbook,
        &Operation::DeleteRows {
            sheet: "Missing".to_owned(),
            first: 0,
            count: 1,
        },
    );
    assert!(matches!(result, Err(Error::NoSuchSheet(name)) if name == "Missing"));
}

#[test]
fn a_deletion_that_cuts_an_array_formula_is_refused() -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.fill_array(
        CellPos { row: 0, col: 0 },
        CellPos { row: 2, col: 0 },
        "ROW(1:3)",
    )?;
    builder.finish();
    let result = apply(
        &mut workbook,
        &Operation::DeleteRows {
            sheet: "S1".to_owned(),
            first: 1,
            count: 1,
        },
    );
    assert!(matches!(result, Err(Error::ArrayFormula)));
    Ok(())
}

#[test]
fn the_cells_after_the_deleted_columns_move_and_the_formulas_follow() -> TestResult {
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
    apply(
        &mut workbook,
        &Operation::DeleteColumns {
            sheet: "S1".to_owned(),
            first: 1,
            count: 1,
        },
    )?;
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
fn the_shared_formulas_of_another_sheet_are_written_out_with_the_rewritten_text() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    apply(
        &mut workbook,
        &Operation::DeleteRows {
            sheet: "S1".to_owned(),
            first: 1,
            count: 2,
        },
    )?;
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
fn a_deletion_that_fails_leaves_the_workbook_as_it_was() -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.fill_array(
        CellPos { row: 0, col: 0 },
        CellPos { row: 2, col: 0 },
        "ROW(1:3)",
    )?;
    builder.finish();
    shared_sheet(&mut workbook)?;
    let result = apply(
        &mut workbook,
        &Operation::DeleteRows {
            sheet: "S1".to_owned(),
            first: 1,
            count: 1,
        },
    );
    assert!(matches!(result, Err(Error::ArrayFormula)));
    assert_eq!(
        formula_text(&workbook, "S2", 0, 1).as_deref(),
        Some("SUM(S1!A1:A5)")
    );
    assert_eq!(formula_text(&workbook, "S2", 19, 1), None);
    Ok(())
}

#[test]
fn a_span_beyond_the_coordinates_is_refused() {
    let mut workbook = Workbook::new();
    let builder = workbook.sheet_builder("S1");
    builder.finish();
    let result = apply(
        &mut workbook,
        &Operation::DeleteRows {
            sheet: "S1".to_owned(),
            first: u32::MAX,
            count: 2,
        },
    );
    assert!(matches!(result, Err(Error::OutOfRange)));
}

#[test]
fn a_replacement_by_values_keeps_the_shared_formulas_that_stay() -> TestResult {
    let mut workbook = Workbook::new();
    put(&mut workbook, &[(0, 0, Value::Number(1.0), None, false)])?;
    shared_sheet(&mut workbook)?;
    apply(
        &mut workbook,
        &Operation::ToValues {
            sheet: "S2".to_owned(),
            first: CellPos { row: 0, col: 1 },
            last: CellPos { row: 0, col: 1 },
        },
    )?;
    assert_eq!(formula_text(&workbook, "S2", 0, 1), None);
    assert_eq!(
        formula_text(&workbook, "S2", 19, 1).as_deref(),
        Some("SUM('S1'!A20:A24)")
    );
    Ok(())
}

#[test]
fn the_formulas_that_read_a_whole_line_are_calculated_again_after_a_deletion() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, Value::Number(1.0), None, false),
            (1, 0, Value::Number(2.0), None, false),
            (0, 1, Value::Number(3.0), Some("SUM(A:A)"), false),
        ],
    )?;
    apply(
        &mut workbook,
        &Operation::DeleteRows {
            sheet: "S1".to_owned(),
            first: 1,
            count: 1,
        },
    )?;
    assert!(cell(&workbook, 0, 1).ok_or("no cell")?.stale);
    Ok(())
}

fn search(text: &str, by_row: bool) -> sheetrs_ops::Search {
    sheetrs_ops::Search {
        text: text.to_owned(),
        matching: sheetrs_ops::Matching::Whole,
        case_sensitive: true,
        by_row,
        needle: sheetrs_ops::Needle::Constant,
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
fn find_visits_by_column_unless_asked_by_row() -> TestResult {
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
    let by_column = sheetrs_ops::find(&workbook, &sheet_ref(), &search("x", false), None)?;
    assert_eq!(positions(&by_column), [(1, 0), (0, 1), (1, 1)]);
    let by_row = sheetrs_ops::find(&workbook, &sheet_ref(), &search("x", true), None)?;
    assert_eq!(positions(&by_row), [(0, 1), (1, 0), (1, 1)]);
    Ok(())
}

#[test]
fn find_covers_the_scope_in_the_order_it_is_given_and_reports_a_cell_once() -> TestResult {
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
    let found = sheetrs_ops::find(&workbook, &sheet_ref(), &search("x", false), Some(&scope))?;
    assert_eq!(positions(&found), [(5, 5), (0, 1)]);
    Ok(())
}

#[test]
fn find_by_whole_cell_or_part_and_by_case() -> TestResult {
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
        positions(&sheetrs_ops::find(&workbook, &sheet_ref(), &query, None)?),
        []
    );
    query.case_sensitive = false;
    assert_eq!(
        positions(&sheetrs_ops::find(&workbook, &sheet_ref(), &query, None)?),
        [(0, 0)]
    );
    query.matching = sheetrs_ops::Matching::Contains;
    assert_eq!(
        positions(&sheetrs_ops::find(&workbook, &sheet_ref(), &query, None)?),
        [(0, 0), (1, 0)]
    );
    Ok(())
}

#[test]
fn find_on_a_missing_sheet_or_a_name_is_an_error() {
    let workbook = Workbook::new();
    assert!(matches!(
        sheetrs_ops::find(&workbook, &sheet_ref(), &search("x", false), None),
        Err(Error::NoSuchSheet(_))
    ));
    let name = sheetrs_ops::NameRef {
        name: "n".to_owned(),
        sheet: None,
    }
    .into();
    assert!(matches!(
        sheetrs_ops::find(&workbook, &name, &search("x", false), None),
        Err(Error::UnsupportedReference)
    ));
}

#[test]
fn find_covers_lines_and_swapped_corners_and_nothing_for_empty_input() -> TestResult {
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
        sheetrs_ops::find(&workbook, &target, query, None).map(|cells| positions(&cells))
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
