//! `select` and `find` give references, and the kind of a reference decides which operations take
//! it: an operation acts on every reference an expression gives, in order.

use sheetrs_calc::Clock;
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};
use sheetrs_ops::{
    CellsRef, Clipboard, ColumnsRef, Error, Matching, NameRef, Notes, Operation, Part,
    PasteSpecial, Reference, Refs, RowsRef, Search, SheetRef, execute, find, offset, optimize,
    span, take_part, used_range,
};
use sheetrs_testkit::ops;

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn number(value: f64) -> Cell {
    Cell {
        value: Value::Number(value),
        formula: None,
        stale: false,
    }
}

fn text(value: &str) -> Cell {
    Cell {
        value: Value::Text(value.into()),
        formula: None,
        stale: false,
    }
}

/// `S1` is a grid of numbers with the text `x` at B2 and C3; `S2` is empty.
fn workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut first = workbook.sheet_builder("S1");
    for row in 0..9 {
        for col in 0..4 {
            let cell = match (row, col) {
                (1, 1) | (2, 2) => text("x"),
                _ => number(f64::from(row * 4 + col)),
            };
            first.set(CellPos { row, col }, &cell)?;
        }
    }
    first.finish();
    workbook.sheet_builder("S2").finish();
    Ok(workbook)
}

fn sheet(name: &str) -> Reference {
    SheetRef {
        sheet: name.to_owned(),
    }
    .into()
}

fn cells(name: &str, first: (u32, u32), last: (u32, u32)) -> Reference {
    CellsRef {
        sheet: name.to_owned(),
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

fn columns(name: &str, first: u32, count: u32) -> Reference {
    ColumnsRef {
        sheet: name.to_owned(),
        first,
        count,
    }
    .into()
}

fn rows(name: &str, first: u32, count: u32) -> Reference {
    RowsRef {
        sheet: name.to_owned(),
        first,
        count,
    }
    .into()
}

fn search() -> Search {
    Search {
        text: "x".to_owned(),
        matching: Matching::Whole,
        case_sensitive: false,
        by_row: false,
        syntax: sheetrs_ops::Syntax::Text,
        look_in: sheetrs_ops::SearchIn::Values,
        filtered_rows: false,
    }
}

fn value(book: &Workbook, row: u32, col: u32) -> Option<Value> {
    Some(book.sheet("S1")?.get(CellPos { row, col })?.to_cell().value)
}

fn run(book: &mut Workbook, operation: &Operation) -> Result<(), Error> {
    sheetrs_ops::apply(
        book,
        operation,
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    )
}

#[test]
fn select_gives_the_part_of_a_reference() -> TestResult {
    let book = workbook()?;
    let block = cells("S1", (2, 1), (4, 3));
    assert_eq!(take_part(&book, &block, Part::Sheet)?, sheet("S1"));
    assert_eq!(
        take_part(&book, &block, Part::Columns)?,
        columns("S1", 1, 3)
    );
    assert_eq!(take_part(&book, &block, Part::Rows)?, rows("S1", 2, 3));
    Ok(())
}

#[test]
fn the_corners_of_a_block_in_either_order_cover_the_same_lines() -> TestResult {
    let book = workbook()?;
    let swapped = cells("S1", (4, 3), (2, 1));
    assert_eq!(
        take_part(&book, &swapped, Part::Columns)?,
        columns("S1", 1, 3)
    );
    assert_eq!(take_part(&book, &swapped, Part::Rows)?, rows("S1", 2, 3));
    Ok(())
}

#[test]
fn a_reference_spans_all_of_the_other_lines() -> TestResult {
    let book = workbook()?;
    assert_eq!(
        take_part(&book, &columns("S1", 2, 1), Part::Rows)?,
        rows("S1", 0, sheetrs_core::MAX_ROWS)
    );
    assert_eq!(
        take_part(&book, &rows("S1", 2, 1), Part::Columns)?,
        columns("S1", 0, sheetrs_core::MAX_COLS)
    );
    assert_eq!(
        take_part(&book, &sheet("S1"), Part::Columns)?,
        columns("S1", 0, sheetrs_core::MAX_COLS)
    );
    assert_eq!(
        take_part(&book, &columns("S1", 2, 1), Part::Sheet)?,
        sheet("S1")
    );
    Ok(())
}

#[test]
fn a_defined_name_is_the_range_it_points_at() -> TestResult {
    let mut book = workbook()?;
    run(
        &mut book,
        &Operation::AddName {
            target: NameRef {
                name: "block".to_owned(),
                sheet: None,
            },
            expression: "S1!$B$3:$C$5".to_owned(),
        },
    )?;
    let name: Reference = NameRef {
        name: "block".to_owned(),
        sheet: None,
    }
    .into();
    assert_eq!(take_part(&book, &name, Part::Columns)?, columns("S1", 1, 2));
    assert_eq!(take_part(&book, &name, Part::Rows)?, rows("S1", 2, 3));
    Ok(())
}

#[test]
fn find_gives_references_to_cells() -> TestResult {
    let book = workbook()?;
    let found = find(&book, &[sheet("S1")], &search())?;
    let found: Vec<Reference> = found.into_iter().map(Reference::from).collect();
    assert_eq!(
        found,
        [cells("S1", (1, 1), (1, 1)), cells("S1", (2, 2), (2, 2))]
    );
    Ok(())
}

#[test]
fn an_expression_gives_its_references_in_order() -> TestResult {
    let book = workbook()?;
    let expression = Refs::Many(vec![
        columns("S1", 3, 1).into(),
        Refs::take_part(Refs::find(sheet("S1"), search()), Part::Rows),
        Refs::take_part(cells("S2", (0, 0), (1, 1)), Part::Sheet),
    ]);
    assert_eq!(
        expression.resolve(&book)?,
        [
            columns("S1", 3, 1),
            rows("S1", 1, 1),
            rows("S1", 2, 1),
            sheet("S2")
        ]
    );
    Ok(())
}

#[test]
fn a_literal_reference_needs_nothing_of_the_workbook() {
    let literal = Refs::take_part(cells("S1", (0, 1), (0, 2)), Part::Columns);
    assert_eq!(literal.literal(), Some(vec![columns("S1", 1, 2)]));
    assert!(!literal.finds());
}

#[test]
fn a_search_needs_the_workbook() {
    let searched = Refs::take_part(Refs::find(sheet("S1"), search()), Part::Rows);
    assert_eq!(searched.literal(), None);
    assert!(searched.finds());
}

#[test]
fn a_name_needs_the_workbook_without_being_a_search() {
    let named: Refs = NameRef {
        name: "n".to_owned(),
        sheet: None,
    }
    .into();
    assert_eq!(named.literal(), None);
    assert!(!named.finds());
}

#[test]
fn delete_takes_the_lines_of_a_search() -> TestResult {
    let mut book = workbook()?;
    run(
        &mut book,
        &Operation::Delete {
            target: Refs::take_part(Refs::find(sheet("S1"), search()), Part::Columns),
        },
    )?;
    // The columns 1 and 2 are gone; what was in column 3 is in column 1.
    assert_eq!(value(&book, 0, 1), Some(Value::Number(3.0)));
    assert_eq!(value(&book, 0, 2), None);
    Ok(())
}

#[test]
fn several_references_of_a_sheet_delete_as_one() -> TestResult {
    let mut book = workbook()?;
    run(
        &mut book,
        &Operation::Delete {
            target: Refs::Many(vec![rows("S1", 1, 1).into(), rows("S1", 3, 1).into()]),
        },
    )?;
    // Rows 1 and 3 of the workbook as it was: row 2 is now row 1 and row 4 is row 2.
    assert_eq!(value(&book, 1, 0), Some(Value::Number(8.0)));
    assert_eq!(value(&book, 2, 0), Some(Value::Number(16.0)));
    Ok(())
}

/// The rows and the columns of `S1` that are hidden, and whether `S2` is.
type Hidden = (Vec<u32>, Vec<u32>, bool);

#[test]
fn hide_takes_rows_columns_and_sheets() -> TestResult {
    let mut book = workbook()?;
    run(
        &mut book,
        &Operation::Hide {
            target: hide_target(),
        },
    )?;
    assert_eq!(hidden(&book), Some((vec![1, 2], vec![0], true)));
    Ok(())
}

#[test]
fn show_takes_rows_columns_and_sheets() -> TestResult {
    let mut book = workbook()?;
    run(
        &mut book,
        &Operation::Hide {
            target: hide_target(),
        },
    )?;
    run(
        &mut book,
        &Operation::Show {
            target: hide_target(),
        },
    )?;
    assert_eq!(hidden(&book), Some((vec![], vec![], false)));
    Ok(())
}

fn hide_target() -> Refs {
    Refs::Many(vec![
        rows("S1", 1, 2).into(),
        columns("S1", 0, 1).into(),
        sheet("S2").into(),
    ])
}

fn hidden(book: &Workbook) -> Option<Hidden> {
    let view = book.sheet("S1")?;
    let lines = |attrs: Vec<(u32, u32, &sheetrs_core::LineAttrs)>| -> Vec<u32> {
        attrs
            .into_iter()
            .filter(|(_, _, attrs)| attrs.visibility.is_hidden())
            .flat_map(|(first, last, _)| first..=last)
            .collect()
    };
    Some((
        lines(view.row_attrs().collect()),
        lines(view.column_attrs().collect()),
        book.sheet("S2")?.visibility() != sheetrs_core::Visibility::Visible,
    ))
}

#[test]
fn insert_takes_the_lines_it_covers() -> TestResult {
    let mut book = workbook()?;
    run(
        &mut book,
        &Operation::Insert {
            target: rows("S1", 1, 2).into(),
        },
    )?;
    assert_eq!(value(&book, 1, 0), None);
    assert_eq!(value(&book, 3, 0), Some(Value::Number(4.0)));
    Ok(())
}

fn cleared_by_a_cell_and_a_search() -> Result<(Workbook, u64), Box<dyn std::error::Error>> {
    let mut book = workbook()?;
    let before = book.fingerprint();
    run(
        &mut book,
        &Operation::Clear {
            target: Refs::Many(vec![
                cells("S1", (0, 0), (0, 0)).into(),
                Refs::find(sheet("S1"), search()),
            ]),
            notes: Notes::Keep,
        },
    )?;
    Ok((book, before))
}

#[test]
fn clear_empties_the_cell_of_the_first_reference() -> TestResult {
    let (book, _) = cleared_by_a_cell_and_a_search()?;
    assert_eq!(value(&book, 0, 0), Some(Value::Empty));
    Ok(())
}

#[test]
fn clear_empties_the_first_cell_that_the_search_finds() -> TestResult {
    let (book, _) = cleared_by_a_cell_and_a_search()?;
    assert_eq!(value(&book, 1, 1), Some(Value::Empty));
    Ok(())
}

#[test]
fn clear_empties_the_last_cell_that_the_search_finds() -> TestResult {
    let (book, _) = cleared_by_a_cell_and_a_search()?;
    assert_eq!(value(&book, 2, 2), Some(Value::Empty));
    Ok(())
}

#[test]
fn clear_leaves_a_cell_that_the_search_does_not_find() -> TestResult {
    let (book, _) = cleared_by_a_cell_and_a_search()?;
    assert_eq!(value(&book, 3, 0), Some(Value::Number(12.0)));
    Ok(())
}

#[test]
fn clear_changes_the_workbook() -> TestResult {
    let (book, before) = cleared_by_a_cell_and_a_search()?;
    assert_ne!(book.fingerprint(), before);
    Ok(())
}

#[test]
fn to_values_acts_on_the_sheet_that_a_selection_gives() -> TestResult {
    let mut book = Workbook::new();
    let mut builder = book.sheet_builder("S1");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(3.0),
            formula: Some(Formula::Text("1+2".to_owned())),
            stale: false,
        },
    )?;
    builder.finish();
    run(
        &mut book,
        &Operation::ToValues {
            target: Refs::take_part(cells("S1", (0, 0), (0, 0)), Part::Sheet),
        },
    )?;
    let converted = book
        .sheet("S1")
        .and_then(|view| view.get(CellPos { row: 0, col: 0 }))
        .map(|found| found.to_cell())
        .ok_or("no cell")?;
    assert_eq!(converted.value, Value::Number(3.0));
    assert_eq!(converted.formula, None);
    Ok(())
}

#[test]
fn an_expression_that_gives_nothing_changes_nothing() -> TestResult {
    let mut book = workbook()?;
    let before = book.fingerprint();
    for operation in [
        Operation::Delete {
            target: Refs::Many(Vec::new()),
        },
        Operation::Clear {
            target: Refs::Many(Vec::new()),
            notes: Notes::Keep,
        },
        Operation::ToValues {
            target: Refs::find(
                sheet("S2"),
                Search {
                    text: "nothing".to_owned(),
                    ..search()
                },
            ),
        },
    ] {
        run(&mut book, &operation)?;
    }
    assert_eq!(book.fingerprint(), before);
    Ok(())
}

/// What each kind of reference does in each operation: the kinds that an operation does not take
/// are `Error::UnsupportedReference`, whatever came before them in the expression.
#[test]
fn the_kind_of_a_reference_decides_what_an_operation_takes() -> TestResult {
    let named: Reference = NameRef {
        name: "n".to_owned(),
        sheet: None,
    }
    .into();
    let unsupported = |operation: &Operation,
                       kind: &str|
     -> Result<(), Box<dyn std::error::Error>> {
        let mut book = workbook()?;
        let before = book.fingerprint();
        let result = run(&mut book, operation);
        assert!(
            matches!(&result, Err(Error::UnsupportedReference { kind: found, .. }) if *found == kind),
            "{kind}: {result:?}"
        );
        assert_eq!(book.fingerprint(), before, "{kind}");
        Ok(())
    };
    for (reference, kind) in [(cells("S1", (0, 0), (0, 0)), "cells"), (named, "name")] {
        let target = || Refs::Many(vec![rows("S1", 1, 1).into(), reference.clone().into()]);
        if kind != "name" {
            unsupported(&Operation::Delete { target: target() }, kind)?;
        }
        unsupported(&Operation::Insert { target: target() }, kind)?;
        unsupported(&Operation::Hide { target: target() }, kind)?;
        unsupported(&Operation::Show { target: target() }, kind)?;
    }
    // Rows and columns do not take a sheet to insert before.
    unsupported(
        &Operation::Insert {
            target: sheet("S1").into(),
        },
        "sheet",
    )?;
    Ok(())
}

#[test]
fn delete_takes_a_defined_name() -> TestResult {
    let mut book = workbook()?;
    let name = NameRef {
        name: "block".to_owned(),
        sheet: None,
    };
    run(
        &mut book,
        &Operation::AddName {
            target: name.clone(),
            expression: "S1!$B$3:$C$5".to_owned(),
        },
    )?;
    run(
        &mut book,
        &Operation::Delete {
            target: Refs::Many(vec![name.clone().into(), rows("S1", 8, 1).into()]),
        },
    )?;
    // The name is gone and the cells it pointed at stay.
    assert_eq!(book.names().len(), 0);
    assert_eq!(value(&book, 3, 1), Some(Value::Number(13.0)));
    Ok(())
}

#[test]
fn a_defined_name_deleted_is_not_found_to_delete_again() -> TestResult {
    let mut book = workbook()?;
    let name = NameRef {
        name: "block".to_owned(),
        sheet: None,
    };
    run(
        &mut book,
        &Operation::AddName {
            target: name.clone(),
            expression: "S1!$B$3:$C$5".to_owned(),
        },
    )?;
    run(&mut book, &Operation::delete_name(name.clone()))?;
    let again = run(&mut book, &Operation::delete_name(name));
    assert!(matches!(again, Err(Error::NoSuchName(_))), "{again:?}");
    Ok(())
}

fn name(text: &str) -> NameRef {
    NameRef {
        name: text.to_owned(),
        sheet: None,
    }
}

fn value_of(book: &Workbook, sheet: &str, row: u32, col: u32) -> Option<Value> {
    Some(
        book.sheet(sheet)?
            .get(CellPos { row, col })?
            .to_cell()
            .value,
    )
}

/// A workbook whose names `block` and `destination` point at ranges of `S1` and `S2`.
fn book_with_the_names_of_the_clipboard() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = workbook()?;
    for (target, expression) in [("block", "S1!$B$3:$C$5"), ("destination", "S2!$C$3:$D$4")] {
        run(
            &mut book,
            &Operation::AddName {
                target: name(target),
                expression: expression.to_owned(),
            },
        )?;
    }
    Ok(book)
}

fn sheet_copied_and_pasted() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = book_with_the_names_of_the_clipboard()?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut book,
        &Operation::Copy {
            target: sheet("S1").into(),
        },
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    sheetrs_ops::apply(
        &mut book,
        &Operation::Paste {
            target: sheet("S2").into(),
        },
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    Ok(book)
}

fn name_copied_and_pasted() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = book_with_the_names_of_the_clipboard()?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut book,
        &Operation::Copy {
            target: Reference::from(name("block")).into(),
        },
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    sheetrs_ops::apply(
        &mut book,
        &Operation::Paste {
            target: Reference::from(name("destination")).into(),
        },
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    Ok(book)
}

#[test]
fn a_sheet_pasted_into_a_sheet_starts_at_its_first_cell() -> TestResult {
    let book = sheet_copied_and_pasted()?;
    assert_eq!(value_of(&book, "S2", 0, 0), Some(Value::Number(0.0)));
    Ok(())
}

#[test]
fn a_sheet_copied_is_every_cell_of_it() -> TestResult {
    let book = sheet_copied_and_pasted()?;
    assert_eq!(value_of(&book, "S2", 8, 3), Some(Value::Number(35.0)));
    Ok(())
}

#[test]
fn a_name_pasted_into_a_name_starts_at_the_first_cell_of_its_range() -> TestResult {
    let book = name_copied_and_pasted()?;
    assert_eq!(value_of(&book, "S2", 2, 2), Some(Value::Number(9.0)));
    Ok(())
}

#[test]
fn a_name_copied_is_every_cell_of_its_range() -> TestResult {
    let book = name_copied_and_pasted()?;
    assert_eq!(value_of(&book, "S2", 4, 3), Some(Value::Number(18.0)));
    Ok(())
}

#[test]
fn a_name_is_not_cut() -> TestResult {
    let mut book = book_with_the_names_of_the_clipboard()?;
    let clipboard = Clipboard::new();
    let result = sheetrs_ops::apply(
        &mut book,
        &Operation::Cut {
            target: Reference::from(name("block")).into(),
        },
        sheetrs_ops::Clock::Local,
        &clipboard,
    );
    assert!(
        matches!(
            &result,
            Err(Error::UnsupportedReference { kind: "name", .. })
        ),
        "{result:?}"
    );
    Ok(())
}

#[test]
fn a_refused_cut_of_a_name_changes_nothing() -> TestResult {
    let mut book = book_with_the_names_of_the_clipboard()?;
    let before = book.fingerprint();
    let clipboard = Clipboard::new();
    let result = sheetrs_ops::apply(
        &mut book,
        &Operation::Cut {
            target: Reference::from(name("block")).into(),
        },
        sheetrs_ops::Clock::Local,
        &clipboard,
    );
    let _ = result;
    assert_eq!(book.fingerprint(), before);
    Ok(())
}

fn book_with_the_name_block() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = workbook()?;
    run(
        &mut book,
        &Operation::AddName {
            target: name("block"),
            expression: "S1!$B$3:$C$5".to_owned(),
        },
    )?;
    Ok(book)
}

#[test]
fn offset_moves_cells_down_and_right() -> TestResult {
    let book = book_with_the_name_block()?;
    let block = cells("S1", (2, 1), (4, 2));
    assert_eq!(offset(&book, &block, 1, 2)?, cells("S1", (3, 3), (5, 4)));
    Ok(())
}

#[test]
fn offset_moves_cells_up_and_left() -> TestResult {
    let book = book_with_the_name_block()?;
    let block = cells("S1", (2, 1), (4, 2));
    assert_eq!(offset(&book, &block, -2, -1)?, cells("S1", (0, 0), (2, 1)));
    Ok(())
}

#[test]
fn offset_moves_columns() -> TestResult {
    let book = book_with_the_name_block()?;
    assert_eq!(
        offset(&book, &columns("S1", 1, 2), 0, 3)?,
        columns("S1", 4, 2)
    );
    Ok(())
}

#[test]
fn offset_moves_rows() -> TestResult {
    let book = book_with_the_name_block()?;
    assert_eq!(offset(&book, &rows("S1", 4, 2), -1, 0)?, rows("S1", 3, 2));
    Ok(())
}

#[test]
fn offset_moves_the_range_that_a_name_points_at_and_gives_cells() -> TestResult {
    let book = book_with_the_name_block()?;
    assert_eq!(
        offset(&book, &name("block").into(), 0, 1)?,
        cells("S1", (2, 2), (4, 3))
    );
    Ok(())
}

#[test]
fn offset_refuses_a_sheet() -> TestResult {
    let book = workbook()?;
    let sheet_moved = offset(&book, &sheet("S1"), 1, 0);
    assert!(
        matches!(
            &sheet_moved,
            Err(Error::UnsupportedReference { kind: "sheet", .. })
        ),
        "{sheet_moved:?}"
    );
    Ok(())
}

#[test]
fn offset_refuses_to_leave_the_sheet() -> TestResult {
    let book = workbook()?;
    for (reference, rows_by, columns_by) in [
        (cells("S1", (0, 0), (0, 0)), -1, 0),
        (cells("S1", (0, 0), (0, 0)), 0, -1),
        (
            cells("S1", (0, 0), (0, 0)),
            i64::from(sheetrs_core::MAX_ROWS),
            0,
        ),
        (columns("S1", 0, 2), 1, 0),
        (rows("S1", 0, 2), 0, 1),
        (
            columns("S1", 0, 2),
            0,
            i64::from(sheetrs_core::MAX_COLS) - 1,
        ),
    ] {
        let moved = offset(&book, &reference, rows_by, columns_by);
        assert!(matches!(&moved, Err(Error::OffsetOutOfRange)), "{moved:?}");
    }
    Ok(())
}

#[test]
fn an_offset_beyond_what_a_number_holds_is_out_of_range_not_an_overflow() -> TestResult {
    let book = workbook()?;
    for extreme in [i64::MAX, i64::MIN] {
        for (rows_by, columns_by) in [(extreme, 0), (0, extreme)] {
            let moved = offset(&book, &cells("S1", (1, 1), (1, 1)), rows_by, columns_by);
            assert!(matches!(&moved, Err(Error::OffsetOutOfRange)), "{moved:?}");
        }
    }
    Ok(())
}

#[test]
fn offset_refuses_a_name_that_is_not_defined() -> TestResult {
    let book = workbook()?;
    let missing = offset(&book, &name("missing").into(), 0, 1);
    assert!(matches!(&missing, Err(Error::NoSuchName(_))), "{missing:?}");
    Ok(())
}

/// The cell that holds `x` first is B2: one column to its right is C2, and its row moved down by
/// one is the row of C3.
fn offset_of_a_search() -> Refs {
    Refs::offset(Refs::find(cells("S1", (0, 0), (8, 3)), search()), 1, 1)
}

#[test]
fn an_offset_of_a_search_needs_the_workbook_and_is_a_search() {
    let expression = offset_of_a_search();
    assert!(expression.finds());
    assert_eq!(expression.literal(), None);
}

#[test]
fn an_offset_of_a_search_resolves_to_the_cells_moved() -> TestResult {
    let book = workbook()?;
    let expression = offset_of_a_search();
    assert_eq!(
        expression.resolve(&book)?,
        [cells("S1", (2, 2), (2, 2)), cells("S1", (3, 3), (3, 3))]
    );
    Ok(())
}

#[test]
fn the_search_moved_by_an_offset_is_where_an_operation_acts() -> TestResult {
    let mut book = workbook()?;
    run(
        &mut book,
        &Operation::Clear {
            target: offset_of_a_search(),
            notes: Notes::Keep,
        },
    )?;
    assert_eq!(value(&book, 2, 2), Some(Value::Empty));
    assert_eq!(value(&book, 3, 3), Some(Value::Empty));
    Ok(())
}

#[test]
fn an_offset_of_a_literal_needs_nothing_of_the_workbook() {
    let literal = Refs::offset(cells("S1", (0, 0), (0, 0)), 1, 0);
    assert_eq!(literal.literal(), Some(vec![cells("S1", (1, 0), (1, 0))]));
}

#[test]
fn an_offset_that_leaves_the_sheet_is_an_error_only_when_it_runs() -> TestResult {
    let mut book = workbook()?;
    let outside = Refs::offset(cells("S1", (0, 0), (0, 0)), -1, 0);
    assert_eq!(outside.literal(), None);
    assert!(matches!(
        run(
            &mut book,
            &Operation::Clear {
                target: outside,
                notes: Notes::Keep
            }
        ),
        Err(Error::OffsetOutOfRange)
    ));
    Ok(())
}

#[test]
fn an_unknown_sheet_changes_nothing() -> TestResult {
    let mut book = workbook()?;
    let before = book.fingerprint();
    for operation in [
        Operation::Delete {
            target: Refs::Many(vec![rows("S1", 1, 1).into(), rows("Other", 1, 1).into()]),
        },
        Operation::Hide {
            target: Refs::Many(vec![rows("S1", 1, 1).into(), sheet("Other").into()]),
        },
        Operation::Insert {
            target: Refs::Many(vec![rows("S1", 1, 1).into(), rows("Other", 1, 1).into()]),
        },
        Operation::Clear {
            target: Refs::Many(vec![
                cells("S1", (0, 0), (0, 0)).into(),
                sheet("Other").into(),
            ]),
            notes: Notes::Keep,
        },
        Operation::ToValues {
            target: Refs::Many(vec![
                cells("S1", (0, 0), (0, 0)).into(),
                sheet("Other").into(),
            ]),
        },
    ] {
        let result = run(&mut book, &operation);
        assert!(matches!(result, Err(Error::NoSuchSheet(_))), "{result:?}");
        assert_eq!(book.fingerprint(), before);
    }
    Ok(())
}

#[test]
fn a_failed_show_leaves_the_hidden_rows_hidden() -> TestResult {
    let mut book = workbook()?;
    run(
        &mut book,
        &Operation::Hide {
            target: rows("S1", 1, 1).into(),
        },
    )?;
    let before = book.fingerprint();
    let result = run(
        &mut book,
        &Operation::Show {
            target: Refs::Many(vec![rows("S1", 1, 1).into(), sheet("Other").into()]),
        },
    );
    assert!(matches!(result, Err(Error::NoSuchSheet(_))), "{result:?}");
    assert_eq!(book.fingerprint(), before);
    Ok(())
}

fn paste_operations_over(found: u32) -> Vec<Operation> {
    let target = Refs::Many(
        (0..found)
            .map(|row| cells("S1", (row, 0), (row, 0)).into())
            .collect(),
    );
    vec![
        Operation::Paste {
            target: target.clone(),
        },
        Operation::PasteSpecial {
            target,
            options: PasteSpecial {
                what: sheetrs_ops::PasteWhat::ALL,
                operation: None,
                skip_empty: false,
                transpose: false,
                shift: None,
            },
        },
    ]
}

#[test]
fn a_paste_over_no_reference_is_refused() -> TestResult {
    let mut book = workbook()?;
    for operation in paste_operations_over(0) {
        let result = run(&mut book, &operation);
        assert!(
            matches!(result, Err(Error::NotOneReference { found: n, .. }) if n == 0),
            "{result:?}"
        );
    }
    Ok(())
}

#[test]
fn a_paste_over_two_references_is_refused() -> TestResult {
    let mut book = workbook()?;
    for operation in paste_operations_over(2) {
        let result = run(&mut book, &operation);
        assert!(
            matches!(result, Err(Error::NotOneReference { found: n, .. }) if n == 2),
            "{result:?}"
        );
    }
    Ok(())
}

#[test]
fn a_refused_paste_changes_nothing() -> TestResult {
    let mut book = workbook()?;
    let before = book.fingerprint();
    for found in [0, 2] {
        for operation in paste_operations_over(found) {
            let _ = run(&mut book, &operation);
        }
    }
    assert_eq!(book.fingerprint(), before);
    Ok(())
}

#[test]
fn a_search_that_finds_one_cell_gives_the_one_reference_to_paste_into() -> TestResult {
    let mut book = workbook()?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut book,
        &Operation::Copy {
            target: cells("S1", (3, 3), (3, 3)).into(),
        },
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    sheetrs_ops::apply(
        &mut book,
        &Operation::Paste {
            target: Refs::find(
                cells("S1", (0, 0), (1, 1)),
                Search {
                    text: "x".to_owned(),
                    ..search()
                },
            ),
        },
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    assert_eq!(value(&book, 1, 1), Some(Value::Number(15.0)));
    Ok(())
}

#[test]
fn an_error_in_a_plan_names_the_operation() -> TestResult {
    let mut book = workbook()?;
    let plan = [
        ops::delete_rows("S1", 0..1),
        Operation::Delete {
            target: cells("S1", (0, 0), (0, 0)).into(),
        },
    ];
    let result = execute(&mut book, &plan, Clock::Fixed(45_000.0), &Clipboard::new());
    assert!(
        matches!(&result, Err(Error::Operation(1, cause)) if matches!(**cause, Error::UnsupportedReference { .. })),
        "{result:?}"
    );
    Ok(())
}

#[test]
fn a_part_of_a_literal_fuses_with_the_lines_it_names() -> TestResult {
    let book = workbook()?;
    let operations = [
        Operation::Delete {
            target: Refs::take_part(cells("S1", (0, 1), (0, 1)), Part::Columns),
        },
        ops::delete_columns("S1", 1..2),
    ];
    let plan = optimize(&book, &operations);
    assert_eq!(plan.operations(), [ops::delete_columns("S1", 1..3)]);
    Ok(())
}

#[test]
fn a_search_is_a_boundary_of_the_plan() -> TestResult {
    let book = workbook()?;
    let searched = Operation::Delete {
        target: Refs::take_part(Refs::find(sheet("S1"), search()), Part::Columns),
    };
    let operations = [
        ops::delete_columns("S1", 3..4),
        searched,
        ops::delete_columns("S1", 3..4),
    ];
    let plan = optimize(&book, &operations);
    assert_eq!(plan.operations(), operations);
    Ok(())
}

#[test]
fn select_takes_the_first_column_of_a_block() -> TestResult {
    let book = workbook()?;
    let block = cells("S1", (2, 1), (4, 3));
    assert_eq!(
        take_part(&book, &block, Part::FirstColumn)?,
        columns("S1", 1, 1)
    );
    Ok(())
}

#[test]
fn select_takes_the_last_column_of_a_block() -> TestResult {
    let book = workbook()?;
    let block = cells("S1", (2, 1), (4, 3));
    assert_eq!(
        take_part(&book, &block, Part::LastColumn)?,
        columns("S1", 3, 1)
    );
    Ok(())
}

#[test]
fn select_takes_the_first_row_of_a_block() -> TestResult {
    let book = workbook()?;
    let block = cells("S1", (2, 1), (4, 3));
    assert_eq!(take_part(&book, &block, Part::FirstRow)?, rows("S1", 2, 1));
    Ok(())
}

#[test]
fn select_takes_the_last_row_of_a_block() -> TestResult {
    let book = workbook()?;
    let block = cells("S1", (2, 1), (4, 3));
    assert_eq!(take_part(&book, &block, Part::LastRow)?, rows("S1", 4, 1));
    Ok(())
}

#[test]
fn select_takes_the_last_column_of_columns() -> TestResult {
    let book = workbook()?;
    assert_eq!(
        take_part(&book, &columns("S1", 2, 3), Part::LastColumn)?,
        columns("S1", 4, 1)
    );
    Ok(())
}

#[test]
fn select_takes_the_last_row_of_columns_as_the_last_row_of_the_sheet() -> TestResult {
    let book = workbook()?;
    assert_eq!(
        take_part(&book, &columns("S1", 2, 3), Part::LastRow)?,
        rows("S1", sheetrs_core::MAX_ROWS - 1, 1)
    );
    Ok(())
}

#[test]
fn select_takes_the_last_column_of_a_sheet_as_the_last_column_of_the_sheet() -> TestResult {
    let book = workbook()?;
    assert_eq!(
        take_part(&book, &sheet("S1"), Part::LastColumn)?,
        columns("S1", sheetrs_core::MAX_COLS - 1, 1)
    );
    Ok(())
}

#[test]
fn the_used_range_is_where_the_sheet_holds_something() -> TestResult {
    let book = workbook()?;
    // `S1` holds numbers in rows 0 to 8 and columns 0 to 3.
    assert_eq!(
        used_range(&book, &columns("S1", 2, 1))?,
        Some(CellsRef {
            sheet: "S1".to_owned(),
            first: CellPos { row: 0, col: 0 },
            last: CellPos { row: 8, col: 3 }
        })
    );
    Ok(())
}

#[test]
fn an_empty_sheet_has_no_used_range() -> TestResult {
    let book = workbook()?;
    assert_eq!(used_range(&book, &sheet("S2"))?, None);
    Ok(())
}

#[test]
fn the_last_column_of_a_used_range_is_the_end_of_the_data() -> TestResult {
    let book = workbook()?;
    let end = Refs::take_part(Refs::used(sheet("S1")), Part::LastColumn);
    assert_eq!(end.resolve(&book)?, [columns("S1", 3, 1)]);
    Ok(())
}

#[test]
fn the_used_range_of_a_missing_sheet_is_an_error() -> TestResult {
    let book = workbook()?;
    assert!(matches!(
        used_range(&book, &sheet("Nope")),
        Err(Error::NoSuchSheet(_))
    ));
    Ok(())
}

#[test]
fn a_span_of_columns_reaches_from_the_start_of_one_to_the_end_of_the_other() -> TestResult {
    let book = workbook()?;
    assert_eq!(
        span(&book, &columns("S1", 1, 1), &columns("S1", 3, 2))?,
        columns("S1", 1, 4)
    );
    Ok(())
}

#[test]
fn a_span_of_columns_is_the_same_whichever_comes_first() -> TestResult {
    let book = workbook()?;
    assert_eq!(
        span(&book, &columns("S1", 3, 2), &columns("S1", 1, 1))?,
        columns("S1", 1, 4)
    );
    Ok(())
}

#[test]
fn a_span_of_rows_reaches_from_the_start_of_one_to_the_end_of_the_other() -> TestResult {
    let book = workbook()?;
    assert_eq!(
        span(&book, &rows("S1", 5, 1), &rows("S1", 2, 1))?,
        rows("S1", 2, 4)
    );
    Ok(())
}

#[test]
fn a_span_of_cells_is_the_block_that_holds_both() -> TestResult {
    let book = workbook()?;
    assert_eq!(
        span(
            &book,
            &cells("S1", (1, 3), (1, 3)),
            &cells("S1", (4, 0), (4, 0))
        )?,
        cells("S1", (1, 0), (4, 3))
    );
    Ok(())
}

#[test]
fn a_span_of_references_of_other_kinds_is_unsupported() -> TestResult {
    let book = workbook()?;
    for (from, to) in [
        (columns("S1", 0, 1), rows("S1", 0, 1)),
        (sheet("S1"), sheet("S1")),
    ] {
        let joined = span(&book, &from, &to);
        assert!(
            matches!(
                &joined,
                Err(Error::UnsupportedReference {
                    operation: "span",
                    ..
                })
            ),
            "{joined:?}"
        );
    }
    Ok(())
}

#[test]
fn a_span_across_sheets_is_refused() -> TestResult {
    let book = workbook()?;
    let across = span(&book, &columns("S1", 0, 1), &columns("S2", 0, 1));
    assert!(
        matches!(&across, Err(Error::SpanAcrossSheets)),
        "{across:?}"
    );
    Ok(())
}

#[test]
fn a_span_from_an_offset_to_the_used_range_resolves_to_the_columns_between() -> TestResult {
    let book = workbook()?;
    // From the column after column B to the end of the data.
    let expression = Refs::span(
        Refs::offset(columns("S1", 1, 1), 0, 1),
        Refs::take_part(Refs::used(sheet("S1")), Part::LastColumn),
    );
    assert_eq!(expression.resolve(&book)?, [columns("S1", 2, 2)]);
    Ok(())
}

#[test]
fn a_span_from_an_offset_to_the_used_range_does_not_search() {
    let expression = Refs::span(
        Refs::offset(columns("S1", 1, 1), 0, 1),
        Refs::take_part(Refs::used(sheet("S1")), Part::LastColumn),
    );
    assert!(!expression.finds());
}

#[test]
fn each_side_of_a_span_has_to_give_one_reference() -> TestResult {
    let book = workbook()?;
    let two = Refs::span(
        Refs::Many(vec![columns("S1", 0, 1).into(), columns("S1", 1, 1).into()]),
        columns("S1", 3, 1),
    );
    assert!(matches!(
        two.resolve(&book),
        Err(Error::NotOneReference {
            operation: "span",
            found: 2
        })
    ));
    Ok(())
}

#[test]
fn a_literal_span_needs_nothing_of_the_workbook() {
    let literal = Refs::span(columns("S1", 1, 1), columns("S1", 3, 1));
    assert_eq!(literal.literal(), Some(vec![columns("S1", 1, 3)]));
}

fn book_for_the_edit_line() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = Workbook::new();
    let two_decimals = book.style_for_format("0.00");
    let percent = book.style_for_format("0%");
    let mut table = book.sheet_builder("S1");
    table.set(CellPos { row: 0, col: 0 }, &number(1.0))?;
    table.set(CellPos { row: 1, col: 0 }, &text("1"))?;
    table.set(CellPos { row: 2, col: 0 }, &number(2.0))?;
    table.set(CellPos { row: 3, col: 0 }, &number(1.0))?;
    table.set(CellPos { row: 4, col: 0 }, &number(0.5))?;
    table.set_cell_style(CellPos { row: 3, col: 0 }, two_decimals);
    table.set_cell_style(CellPos { row: 4, col: 0 }, percent);
    table.finish();
    Ok(book)
}

fn whole(text: &str) -> Search {
    Search {
        text: text.to_owned(),
        matching: Matching::Whole,
        case_sensitive: false,
        by_row: false,
        syntax: sheetrs_ops::Syntax::Text,
        look_in: sheetrs_ops::SearchIn::Values,
        filtered_rows: false,
    }
}

#[test]
fn find_reads_a_number_and_a_text_alike_and_ignores_a_format_that_writes_decimals() -> TestResult {
    let book = book_for_the_edit_line()?;
    let found = find(&book, &[sheet("S1")], &whole("1"))?;
    let found: Vec<Reference> = found.into_iter().map(Reference::from).collect();
    assert_eq!(
        found,
        [
            cells("S1", (0, 0), (0, 0)),
            cells("S1", (1, 0), (1, 0)),
            cells("S1", (3, 0), (3, 0))
        ]
    );
    Ok(())
}

#[test]
fn find_reads_a_percentage_with_its_sign() -> TestResult {
    let book = book_for_the_edit_line()?;
    let found = find(&book, &[sheet("S1")], &whole("50%"))?;
    assert_eq!(
        found.into_iter().map(Reference::from).collect::<Vec<_>>(),
        [cells("S1", (4, 0), (4, 0))]
    );
    Ok(())
}

#[test]
fn find_does_not_read_the_decimals_that_a_format_shows() -> TestResult {
    let book = book_for_the_edit_line()?;
    assert_eq!(find(&book, &[sheet("S1")], &whole("1.00"))?, []);
    Ok(())
}

#[test]
fn the_rows_of_the_matches_of_a_find_are_an_expression_that_finds() {
    let rows_of = Refs::take_part(Refs::find(columns("S1", 0, 1), whole("1")), Part::Rows);
    assert!(rows_of.finds());
}

#[test]
fn the_rows_of_the_matches_of_a_find_resolve_to_the_rows_that_match() -> TestResult {
    let book = book_for_the_edit_line()?;
    let rows_of = Refs::take_part(Refs::find(columns("S1", 0, 1), whole("1")), Part::Rows);
    assert_eq!(
        rows_of.resolve(&book)?,
        [rows("S1", 0, 1), rows("S1", 1, 1), rows("S1", 3, 1)]
    );
    Ok(())
}

#[test]
fn find_in_a_missing_sheet_is_refused() -> TestResult {
    let book = book_for_the_edit_line()?;
    assert!(matches!(
        find(&book, &[sheet("Nope")], &whole("1")),
        Err(Error::NoSuchSheet(name)) if name == "Nope"
    ));
    Ok(())
}
