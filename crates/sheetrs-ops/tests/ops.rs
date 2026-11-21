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

#[test]
fn clearing_a_range_empties_numbers_texts_and_formulas_and_keeps_the_style() -> TestResult {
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
fn clearing_on_a_missing_sheet_is_reported() -> TestResult {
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
fn clearing_marks_the_formulas_of_other_sheets_to_calculate() -> TestResult {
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
fn clearing_an_array_formula_needs_the_whole_array() -> TestResult {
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
fn clearing_whole_lines_and_a_shared_group_leaves_the_rest_readable() -> TestResult {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, text("x"), None, false),
            (3, 2, text("y"), None, false),
        ],
    )?;
    shared_sheet(&mut workbook)?;
    let lines = |target: sheetrs_ops::Reference| Operation::Clear { target };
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
fn deleting_a_name_removes_the_one_of_its_scope_and_marks_the_formulas_to_calculate() -> TestResult
{
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[(0, 1, Value::Number(2.0), Some("G+1"), false)],
    )?;
    workbook.define_name(name_of("G", None));
    workbook.define_name(name_of("G", Some(0)));
    let target = |sheet: Option<&str>| Operation::DeleteName {
        target: sheetrs_ops::NameRef {
            name: "g".to_owned(),
            sheet: sheet.map(str::to_owned),
        },
    };
    apply(&mut workbook, &target(Some("S1")))?;
    assert_eq!(workbook.names().len(), 1);
    assert_eq!(workbook.names()[0].scope, None);
    assert!(cell(&workbook, 0, 1).ok_or("gone")?.stale);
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
fn deleting_a_name_that_is_not_there_or_in_a_missing_sheet_is_reported() {
    let mut workbook = Workbook::new();
    let _ = put(
        &mut workbook,
        &[(0, 1, Value::Number(2.0), Some("G+1"), false)],
    );
    let delete = |sheet: Option<&str>| Operation::DeleteName {
        target: sheetrs_ops::NameRef {
            name: "g".to_owned(),
            sheet: sheet.map(str::to_owned),
        },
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

fn add_rows(first: u32, count: u32) -> Operation {
    Operation::AddRows {
        sheet: "S1".to_owned(),
        first,
        count,
    }
}

fn add_columns(first: u32, count: u32) -> Operation {
    Operation::AddColumns {
        sheet: "S1".to_owned(),
        first,
        count,
    }
}

fn formula_in(workbook: &Workbook, row: u32, col: u32) -> Option<String> {
    formula_text(workbook, "S1", row, col)
}

#[test]
fn inserting_rows_moves_the_cells_from_the_point_and_writes_the_formulas_again() -> TestResult {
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
fn inserting_columns_moves_the_cells_from_the_point_and_writes_the_formulas_again() -> TestResult {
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
fn an_insertion_after_the_end_of_a_range_does_not_make_it_grow() -> TestResult {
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
fn an_insertion_rewrites_the_formulas_of_other_sheets_and_the_names() -> TestResult {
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
fn the_formulas_of_the_sheet_are_calculated_again_after_an_insertion() -> TestResult {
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
    assert!(cell(&workbook, 0, 1).ok_or("no cell")?.stale);
    assert!(cell(&workbook, 2, 1).ok_or("no cell")?.stale);
    Ok(())
}

#[test]
fn an_insertion_that_does_not_fit_is_refused_and_changes_nothing() -> TestResult {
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
        assert!(matches!(result, Err(Error::OutOfRange)), "{label}");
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
fn an_insertion_inside_an_array_formula_is_refused_and_the_others_move() -> TestResult {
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
    assert!(matches!(
        apply(&mut workbook, &add_rows(1, 1)),
        Err(Error::ArrayFormula)
    ));
    assert!(matches!(
        apply(&mut workbook, &add_rows(2, 1)),
        Err(Error::ArrayFormula)
    ));
    assert_eq!(array_rows(&workbook)?, vec![(0, 2), (5, 6)]);
    apply(&mut workbook, &add_rows(3, 1))?;
    assert_eq!(array_rows(&workbook)?, vec![(0, 2), (6, 7)]);
    apply(&mut workbook, &add_rows(0, 1))?;
    assert_eq!(array_rows(&workbook)?, vec![(1, 3), (7, 8)]);
    Ok(())
}

#[test]
fn an_insertion_writes_out_the_shared_formulas_with_the_rewritten_text() -> TestResult {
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
fn the_rows_and_cells_after_an_insertion_keep_their_attributes_and_the_new_ones_take_the_row_above()
-> TestResult {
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
    builder.set_row_attributes(1, "ht=\"30\" customHeight=\"1\"");
    builder.set_row_attributes(2, "hidden=\"1\"");
    builder.set_cell_style(CellPos { row: 1, col: 0 }, 5);
    builder.set_cell_style(CellPos { row: 2, col: 0 }, 6);
    builder.finish();
    apply(&mut workbook, &add_rows(2, 1))?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let rows: Vec<_> = view
        .row_attributes()
        .map(|(first, last, text)| (first, last, text.to_owned()))
        .collect();
    assert_eq!(
        rows,
        vec![
            (1, 1, "ht=\"30\" customHeight=\"1\"".to_owned()),
            (2, 2, "ht=\"30\" customHeight=\"1\" hidden=\"1\"".to_owned()),
            (3, 3, "hidden=\"1\"".to_owned()),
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
fn an_insertion_into_a_sheet_that_is_not_there_is_reported() {
    let mut workbook = Workbook::new();
    let result = apply(
        &mut workbook,
        &Operation::AddColumns {
            sheet: "Missing".to_owned(),
            first: 0,
            count: 1,
        },
    );
    assert!(matches!(result, Err(Error::NoSuchSheet(name)) if name == "Missing"));
}

#[test]
fn rows_inserted_at_the_first_row_have_nothing_above_to_take_and_the_others_move() -> TestResult {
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
    builder.set_row_attributes(0, "ht=\"30\" customHeight=\"1\"");
    builder.set_cell_style(CellPos { row: 0, col: 0 }, 5);
    builder.finish();
    apply(&mut workbook, &add_rows(0, 2))?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let rows: Vec<_> = view
        .row_attributes()
        .map(|(first, last, text)| (first, last, text.to_owned()))
        .collect();
    assert_eq!(
        rows,
        vec![(2, 2, "ht=\"30\" customHeight=\"1\"".to_owned())]
    );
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
fn columns_inserted_take_the_style_on_their_left_and_the_cells_after_them_move() -> TestResult {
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
fn the_attributes_that_fall_off_the_sheet_are_dropped_and_do_not_stop_the_insertion() -> TestResult
{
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
    builder.set_row_attributes(1_048_575, "hidden=\"1\"");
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
    assert_eq!(view.row_attributes().count(), 0);
    assert_eq!(view.styled_cells().count(), 0);
    Ok(())
}
