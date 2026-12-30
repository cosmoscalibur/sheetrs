//! Copy and Cut of several references: as `LibreOffice` takes a selection of several areas
//! (measured with `.uno:Copy` over a `SheetCellRanges`, and compared in `several_areas_make_one_block`
//! of `oracle.rs`).

use sheetrs_core::{Cell, CellPos, ErrorKind, Formula, Value, Workbook};
use sheetrs_ops::{
    AreasFault, CellsRef, Clipboard, ColumnsRef, Error, Operation, PasteOperation, PasteShift,
    PasteSpecial, PasteWhat, Reference, Refs, RowsRef,
};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn pos(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

/// `S1` holds `row * 10 + col + 1` from A1 to G4, except `C1` (the formula `A1+10`, which gives
/// 11), `C2` (a formula that gives `#DIV/0!`) and `E1` (a text); `A1` and `C2` have styles. `S2`
/// holds a 99 in `A1`.
fn workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut first = workbook.sheet_builder("S1");
    for row in 0..4 {
        for col in 0..7 {
            let cell = match (row, col) {
                (0, 2) => Cell {
                    value: Value::Number(11.0),
                    formula: Some(Formula::Text("A1+10".to_owned())),
                    stale: false,
                },
                (1, 2) => Cell {
                    value: Value::Error(ErrorKind::DivZero),
                    formula: Some(Formula::Text("1/0".to_owned())),
                    stale: false,
                },
                (0, 4) => Cell {
                    value: Value::Text("t".into()),
                    formula: None,
                    stale: false,
                },
                _ => Cell {
                    value: Value::Number(f64::from(row * 10 + col + 1)),
                    formula: None,
                    stale: false,
                },
            };
            first.set(pos(row, col), &cell)?;
        }
    }
    first.set_cell_style(pos(0, 0), 7);
    first.set_cell_style(pos(1, 2), 9);
    first.finish();
    let mut second = workbook.sheet_builder("S2");
    second.set(
        pos(0, 0),
        &Cell {
            value: Value::Number(99.0),
            formula: None,
            stale: false,
        },
    )?;
    second.finish();
    Ok(workbook)
}

fn area(sheet: &str, first: (u32, u32), last: (u32, u32)) -> Reference {
    CellsRef {
        sheet: sheet.to_owned(),
        first: pos(first.0, first.1),
        last: pos(last.0, last.1),
    }
    .into()
}

fn areas(references: Vec<Reference>) -> Refs {
    Refs::Many(references.into_iter().map(Refs::One).collect())
}

fn copy(references: Vec<Reference>) -> Operation {
    Operation::Copy {
        target: areas(references),
    }
}

fn paste_at(sheet: &str, row: u32, col: u32) -> Operation {
    Operation::Paste {
        target: area(sheet, (row, col), (row, col)).into(),
    }
}

fn special(row: u32, col: u32, change: impl FnOnce(&mut Operation)) -> Operation {
    let mut operation = Operation::PasteSpecial {
        target: area("S1", (row, col), (row, col)).into(),
        options: PasteSpecial {
            what: PasteWhat::ALL,
            operation: None,
            skip_empty: false,
            transpose: false,
            shift: None,
        },
    };
    change(&mut operation);
    operation
}

fn held(book: &Workbook, sheet: &str, row: u32, col: u32) -> Option<Cell> {
    Some(book.sheet(sheet)?.get(pos(row, col))?.to_cell())
}

fn number(book: &Workbook, row: u32, col: u32) -> Option<f64> {
    match held(book, "S1", row, col)?.value {
        Value::Number(number) => Some(number),
        _ => None,
    }
}

/// The workbook after the areas of columns A and C are copied, the second given first, and pasted at A12.
fn areas_of_the_same_rows_pasted() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = workbook()?;
    let clipboard = Clipboard::new();
    // The second area is given first: the areas keep the order of the sheet.
    let operation = copy(vec![area("S1", (0, 2), (2, 2)), area("S1", (0, 0), (2, 0))]);
    sheetrs_ops::apply(&mut book, &operation, sheetrs_ops::Clock::Local, &clipboard)?;
    sheetrs_ops::apply(
        &mut book,
        &paste_at("S1", 11, 0),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    Ok(book)
}

#[test]
fn areas_that_cover_the_same_rows_go_side_by_side_as_values() -> TestResult {
    let book = areas_of_the_same_rows_pasted()?;
    assert_eq!(number(&book, 11, 0), Some(1.0));
    assert_eq!(number(&book, 13, 0), Some(21.0));
    assert_eq!(number(&book, 13, 1), Some(23.0));
    Ok(())
}

#[test]
fn the_formula_of_an_area_is_pasted_as_its_value() -> TestResult {
    let book = areas_of_the_same_rows_pasted()?;
    let formula = held(&book, "S1", 11, 1).ok_or("no cell")?;
    assert_eq!(formula.value, Value::Number(11.0));
    assert_eq!(formula.formula, None);
    Ok(())
}

#[test]
fn the_error_of_an_area_is_pasted_as_an_error() -> TestResult {
    let book = areas_of_the_same_rows_pasted()?;
    let error = held(&book, "S1", 12, 1).ok_or("no cell")?;
    assert_eq!(error.value, Value::Error(ErrorKind::DivZero));
    assert_eq!(error.formula, None);
    Ok(())
}

#[test]
fn the_styles_of_the_cells_of_areas_go_to_the_place_of_each_cell_in_the_block() -> TestResult {
    let book = areas_of_the_same_rows_pasted()?;
    let view = book.sheet("S1").ok_or("no sheet")?;
    assert_eq!(view.style_at(pos(11, 0)), Some(7));
    assert_eq!(view.style_at(pos(12, 1)), Some(9));
    assert_eq!(view.style_at(pos(12, 0)), None);
    Ok(())
}

fn rows_one_under_the_other() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = workbook()?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut book,
        &copy(vec![area("S1", (2, 0), (2, 2)), area("S1", (0, 0), (0, 2))]),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    sheetrs_ops::apply(
        &mut book,
        &paste_at("S1", 11, 0),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    Ok(book)
}

#[test]
fn the_first_area_by_position_goes_first_whichever_was_copied_first() -> TestResult {
    let book = rows_one_under_the_other()?;
    assert_eq!(number(&book, 11, 0), Some(1.0));
    Ok(())
}

#[test]
fn the_first_area_goes_in_its_columns() -> TestResult {
    let book = rows_one_under_the_other()?;
    assert_eq!(number(&book, 11, 1), Some(2.0));
    Ok(())
}

#[test]
fn the_other_area_goes_under_the_first() -> TestResult {
    let book = rows_one_under_the_other()?;
    assert_eq!(number(&book, 12, 0), Some(21.0));
    Ok(())
}

#[test]
fn the_other_area_goes_in_its_columns() -> TestResult {
    let book = rows_one_under_the_other()?;
    assert_eq!(number(&book, 12, 2), Some(23.0));
    Ok(())
}

#[test]
fn no_row_is_pasted_under_the_last_area() -> TestResult {
    let book = rows_one_under_the_other()?;
    assert_eq!(held(&book, "S1", 13, 0), None);
    Ok(())
}

#[test]
fn references_that_touch_or_overlap_are_one_area_that_keeps_its_formulas() -> TestResult {
    for references in [
        vec![area("S1", (0, 2), (1, 2)), area("S1", (0, 3), (1, 3))],
        vec![area("S1", (0, 2), (1, 3)), area("S1", (0, 3), (1, 3))],
        vec![area("S1", (0, 2), (1, 3)), area("S1", (0, 2), (1, 3))],
    ] {
        let mut book = workbook()?;
        let clipboard = Clipboard::new();
        sheetrs_ops::apply(
            &mut book,
            &copy(references),
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
        sheetrs_ops::apply(
            &mut book,
            &paste_at("S1", 11, 2),
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
        let pasted = held(&book, "S1", 11, 2).ok_or("no cell")?;
        assert_eq!(pasted.formula, Some(Formula::Text("A12+10".to_owned())));
        assert_eq!(number(&book, 11, 3), Some(4.0));
        assert_eq!(held(&book, "S1", 11, 4), None);
    }
    Ok(())
}

fn columns_that_are_apart_pasted() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = workbook()?;
    let clipboard = Clipboard::new();
    let columns = |first| -> Reference {
        ColumnsRef {
            sheet: "S1".to_owned(),
            first,
            count: 1,
        }
        .into()
    };
    sheetrs_ops::apply(
        &mut book,
        &copy(vec![columns(0), columns(3)]),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    sheetrs_ops::apply(
        &mut book,
        &paste_at("S2", 0, 2),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    Ok(book)
}

#[test]
fn the_first_whole_column_goes_first_at_its_top() -> TestResult {
    let book = columns_that_are_apart_pasted()?;
    assert_eq!(
        held(&book, "S2", 0, 2).map(|cell| cell.value),
        Some(Value::Number(1.0))
    );
    Ok(())
}

#[test]
fn the_first_whole_column_goes_first_at_its_fourth_row() -> TestResult {
    let book = columns_that_are_apart_pasted()?;
    assert_eq!(
        held(&book, "S2", 3, 2).map(|cell| cell.value),
        Some(Value::Number(31.0))
    );
    Ok(())
}

#[test]
fn the_other_whole_column_goes_beside_it_at_its_top() -> TestResult {
    let book = columns_that_are_apart_pasted()?;
    assert_eq!(
        held(&book, "S2", 0, 3).map(|cell| cell.value),
        Some(Value::Number(4.0))
    );
    Ok(())
}

#[test]
fn the_other_whole_column_goes_beside_it_at_its_fourth_row() -> TestResult {
    let book = columns_that_are_apart_pasted()?;
    assert_eq!(
        held(&book, "S2", 3, 3).map(|cell| cell.value),
        Some(Value::Number(34.0))
    );
    Ok(())
}

#[test]
fn areas_that_are_not_one_block_are_refused_and_the_clipboard_stays() -> TestResult {
    for references in [
        // Neither the same rows nor the same columns.
        vec![area("S1", (0, 0), (1, 1)), area("S1", (4, 3), (6, 4))],
        vec![area("S1", (0, 0), (0, 0)), area("S1", (2, 3), (2, 3))],
        // The same first row and another height, and the same first column and another width.
        vec![area("S1", (0, 0), (2, 0)), area("S1", (0, 2), (1, 2))],
        vec![area("S1", (0, 0), (0, 2)), area("S1", (2, 0), (2, 1))],
        // An L shape is three areas.
        vec![area("S1", (0, 0), (1, 1)), area("S1", (1, 1), (2, 2))],
    ] {
        let mut book = workbook()?;
        let clipboard = Clipboard::new();
        sheetrs_ops::apply(
            &mut book,
            &copy(vec![area("S1", (0, 0), (0, 0))]),
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
        let result = sheetrs_ops::apply(
            &mut book,
            &copy(references),
            sheetrs_ops::Clock::Local,
            &clipboard,
        );
        assert!(
            matches!(result, Err(Error::ClipboardAreas(AreasFault::Misaligned))),
            "{result:?}"
        );
        sheetrs_ops::apply(
            &mut book,
            &paste_at("S1", 11, 0),
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
        assert_eq!(number(&book, 11, 0), Some(1.0));
        assert_eq!(held(&book, "S1", 11, 1), None);
    }
    Ok(())
}

#[test]
fn areas_of_two_sheets_are_refused() -> TestResult {
    let mut book = workbook()?;
    let before = book.fingerprint();
    let result = sheetrs_ops::apply(
        &mut book,
        &copy(vec![area("S1", (0, 0), (0, 0)), area("S2", (0, 2), (0, 2))]),
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    );
    assert!(
        matches!(result, Err(Error::ClipboardAreas(AreasFault::Sheets))),
        "{result:?}"
    );
    assert_eq!(book.fingerprint(), before);
    Ok(())
}

#[test]
fn cutting_several_areas_is_refused_as_a_cut() -> TestResult {
    let mut book = workbook()?;
    let result = sheetrs_ops::apply(
        &mut book,
        &Operation::Cut {
            target: areas(vec![area("S1", (0, 0), (2, 0)), area("S1", (0, 2), (2, 2))]),
        },
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    );
    assert!(
        matches!(result, Err(Error::ClipboardAreas(AreasFault::Cut))),
        "{result:?}"
    );
    Ok(())
}

#[test]
fn a_refused_cut_of_several_areas_changes_nothing() -> TestResult {
    let mut book = workbook()?;
    let before = book.fingerprint();
    let _ = sheetrs_ops::apply(
        &mut book,
        &Operation::Cut {
            target: areas(vec![area("S1", (0, 0), (2, 0)), area("S1", (0, 2), (2, 2))]),
        },
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    );
    assert_eq!(book.fingerprint(), before);
    Ok(())
}

#[test]
fn a_refused_cut_of_several_areas_leaves_the_clipboard_empty() -> TestResult {
    let mut book = workbook()?;
    let clipboard = Clipboard::new();
    let _ = sheetrs_ops::apply(
        &mut book,
        &Operation::Cut {
            target: areas(vec![area("S1", (0, 0), (2, 0)), area("S1", (0, 2), (2, 2))]),
        },
        sheetrs_ops::Clock::Local,
        &clipboard,
    );
    assert!(clipboard.is_empty());
    Ok(())
}

#[test]
fn references_that_touch_are_one_area_and_one_area_is_cut() -> TestResult {
    let mut book = workbook()?;
    sheetrs_ops::apply(
        &mut book,
        &Operation::Cut {
            target: areas(vec![area("S1", (0, 0), (1, 0)), area("S1", (0, 1), (1, 1))]),
        },
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    )?;
    assert_eq!(
        held(&book, "S1", 0, 0).map(|cell| cell.value),
        Some(Value::Empty)
    );
    Ok(())
}

#[test]
fn the_area_that_was_cut_from_touching_references_is_pasted() -> TestResult {
    let mut book = workbook()?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut book,
        &Operation::Cut {
            target: areas(vec![area("S1", (0, 0), (1, 0)), area("S1", (0, 1), (1, 1))]),
        },
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    sheetrs_ops::apply(
        &mut book,
        &paste_at("S1", 11, 0),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    assert_eq!(number(&book, 11, 1), Some(2.0));
    Ok(())
}

#[test]
fn nothing_to_copy_leaves_the_clipboard_as_it_was() -> TestResult {
    let mut book = workbook()?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut book,
        &copy(Vec::new()),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    assert!(clipboard.is_empty());
    let none: [Reference; 2] = [
        ColumnsRef {
            sheet: "S1".to_owned(),
            first: 0,
            count: 0,
        }
        .into(),
        RowsRef {
            sheet: "S1".to_owned(),
            first: 0,
            count: 0,
        }
        .into(),
    ];
    for none in none {
        sheetrs_ops::apply(
            &mut book,
            &copy(vec![none]),
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
        assert!(clipboard.is_empty());
    }
    Ok(())
}

#[test]
fn a_formula_without_a_result_cannot_be_copied_with_other_areas() -> TestResult {
    let mut book = workbook()?;
    let clipboard = Clipboard::new();
    // What the clipboard held stays after the refusal.
    sheetrs_ops::apply(
        &mut book,
        &copy(vec![area("S1", (1, 1), (1, 1))]),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    book.mark_formulas_stale();
    let result = sheetrs_ops::apply(
        &mut book,
        &copy(vec![area("S1", (0, 0), (0, 0)), area("S1", (0, 2), (0, 2))]),
        sheetrs_ops::Clock::Local,
        &clipboard,
    );
    assert!(matches!(result, Err(Error::NotCalculated)), "{result:?}");
    assert!(!clipboard.is_empty());
    Ok(())
}

fn areas_two() -> Operation {
    copy(vec![area("S1", (0, 0), (2, 0)), area("S1", (0, 3), (2, 3))])
}

/// The block of three rows and two columns becomes two rows and three columns.
fn pasted_transposed() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = workbook()?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut book,
        &areas_two(),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    sheetrs_ops::apply(
        &mut book,
        &special(11, 0, |operation| {
            if let Operation::PasteSpecial { options, .. } = operation {
                options.transpose = true;
            }
        }),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    Ok(book)
}

/// An operation combines the block with the cells it covers.
fn pasted_adding() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = workbook()?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut book,
        &areas_two(),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    sheetrs_ops::apply(
        &mut book,
        &special(1, 3, |operation| {
            if let Operation::PasteSpecial { options, .. } = operation {
                options.operation = Some(PasteOperation::Add);
            }
        }),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    Ok(book)
}

#[test]
fn a_block_of_several_areas_is_transposed_in_its_first_row() -> TestResult {
    let book = pasted_transposed()?;
    assert_eq!(number(&book, 11, 1), Some(11.0));
    Ok(())
}

#[test]
fn a_block_of_several_areas_is_transposed_in_its_second_row_first_column() -> TestResult {
    let book = pasted_transposed()?;
    assert_eq!(number(&book, 12, 0), Some(4.0));
    Ok(())
}

#[test]
fn a_block_of_several_areas_is_transposed_in_its_last_cell() -> TestResult {
    let book = pasted_transposed()?;
    assert_eq!(number(&book, 12, 2), Some(24.0));
    Ok(())
}

#[test]
fn a_block_of_several_areas_is_added_to_the_cells_it_covers() -> TestResult {
    let book = pasted_adding()?;
    assert_eq!(number(&book, 1, 3), Some(15.0));
    Ok(())
}

#[test]
fn a_block_of_several_areas_is_added_in_its_second_column() -> TestResult {
    let book = pasted_adding()?;
    assert_eq!(number(&book, 3, 4), Some(59.0));
    Ok(())
}

#[test]
fn skipping_empty_cells_and_shifting_are_refused_for_several_areas() -> TestResult {
    for change in [
        |operation: &mut Operation| {
            if let Operation::PasteSpecial { options, .. } = operation {
                options.skip_empty = true;
            }
        },
        |operation: &mut Operation| {
            if let Operation::PasteSpecial { options, .. } = operation {
                options.shift = Some(PasteShift::Down);
            }
        },
    ] {
        let mut book = workbook()?;
        let clipboard = Clipboard::new();
        sheetrs_ops::apply(
            &mut book,
            &copy(vec![area("S1", (0, 0), (2, 0)), area("S1", (0, 2), (2, 2))]),
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
        let before = book.fingerprint();
        let result = sheetrs_ops::apply(
            &mut book,
            &special(11, 0, change),
            sheetrs_ops::Clock::Local,
            &clipboard,
        );
        assert!(matches!(result, Err(Error::UnsupportedPaste)), "{result:?}");
        assert_eq!(book.fingerprint(), before);
    }
    Ok(())
}

#[test]
fn the_block_of_several_areas_is_pasted_in_another_workbook() -> TestResult {
    let mut source = workbook()?;
    let mut other = workbook()?;
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut source,
        &copy(vec![area("S1", (0, 0), (2, 0)), area("S1", (0, 2), (2, 2))]),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    sheetrs_ops::apply(
        &mut other,
        &paste_at("S2", 5, 5),
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    assert_eq!(
        held(&other, "S2", 5, 6).map(|cell| cell.value),
        Some(Value::Number(11.0))
    );
    assert_eq!(
        held(&other, "S2", 7, 6).map(|cell| cell.value),
        Some(Value::Number(23.0))
    );
    Ok(())
}
