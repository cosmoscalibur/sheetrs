//! A rectangle of a sheet is replaced by a block of cells, styles, formatted texts and arrays.

use sheetrs_core::{Block, Cell, CellPos, EditError, Formula, StyleRun, Value, Workbook};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

fn number(value: f64) -> Cell {
    Cell {
        value: Value::Number(value),
        formula: None,
        stale: false,
    }
}

fn workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, col, value) in [(0, 0, 1.0), (0, 1, 2.0), (1, 0, 3.0), (5, 5, 9.0)] {
        sheet.set(at(row, col), &number(value))?;
    }
    sheet.set_cell_style(at(0, 0), 7);
    sheet.set_cell_style(at(2, 0), 8);
    sheet.set_rich_text(at(1, 0), "3", "<r>3</r>");
    sheet.finish();
    Ok(workbook)
}

/// Writes a block over the rectangle (0,0)-(1,1) that holds one cell and one style run.
fn write_rectangle() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = workbook()?;
    let block = Block {
        cells: vec![(at(0, 1), number(20.0))],
        styles: vec![StyleRun {
            col: 1,
            first: 0,
            last: 1,
            style: 9,
        }],
        ..Block::default()
    };
    workbook.write_block(0, at(0, 0), at(1, 1), &block)?;
    Ok(workbook)
}

fn held(workbook: &Workbook, row: u32, col: u32) -> Option<Value> {
    workbook
        .sheet("S1")?
        .get(at(row, col))
        .map(|cell| cell.to_cell().value)
}

#[test]
fn block_writes_its_cells_into_the_rectangle() -> TestResult {
    assert_eq!(held(&write_rectangle()?, 0, 1), Some(Value::Number(20.0)));
    Ok(())
}

#[test]
fn block_empties_the_cells_of_the_rectangle_it_does_not_hold() -> TestResult {
    let workbook = write_rectangle()?;
    assert_eq!(held(&workbook, 0, 0), Some(Value::Empty));
    assert_eq!(held(&workbook, 1, 0), Some(Value::Empty));
    Ok(())
}

#[test]
fn block_keeps_the_cells_outside_the_rectangle() -> TestResult {
    assert_eq!(held(&write_rectangle()?, 5, 5), Some(Value::Number(9.0)));
    Ok(())
}

#[test]
fn block_replaces_the_styles_of_the_rectangle_and_keeps_the_ones_outside() -> TestResult {
    let workbook = write_rectangle()?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let styles: Vec<_> = sheet
        .styled_cells()
        .map(|(pos, style)| (pos.row, pos.col, style))
        .collect();
    assert_eq!(styles, vec![(0, 1, 9), (1, 1, 9), (2, 0, 8)]);
    Ok(())
}

#[test]
fn block_drops_the_rich_text_of_the_rectangle() -> TestResult {
    let workbook = write_rectangle()?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert!(sheet.rich_text(at(1, 0)).is_none());
    Ok(())
}

/// Writes a 2x2 array block at (10,0)-(11,1), dynamic.
fn write_array() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = workbook()?;
    let cell = Cell {
        value: Value::Number(0.0),
        formula: Some(Formula::Text("A5:A6*2".to_owned())),
        stale: true,
    };
    let block = Block {
        cells: vec![
            (at(10, 0), cell.clone()),
            (at(10, 1), cell.clone()),
            (at(11, 0), cell.clone()),
            (at(11, 1), cell),
        ],
        arrays: vec![(at(10, 0), at(11, 1), true)],
        ..Block::default()
    };
    workbook.write_block(0, at(10, 0), at(11, 1), &block)?;
    Ok(workbook)
}

#[test]
fn block_that_holds_an_array_records_its_area() -> TestResult {
    let workbook = write_array()?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.array_areas(), &[(at(10, 0), at(11, 1))]);
    Ok(())
}

#[test]
fn block_that_holds_a_dynamic_array_records_its_anchor() -> TestResult {
    let workbook = write_array()?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.dynamic_arrays(), &[at(10, 0)]);
    Ok(())
}

#[test]
fn rectangle_that_covers_an_array_removes_its_area() -> TestResult {
    let mut workbook = write_array()?;
    workbook.write_block(0, at(9, 0), at(12, 2), &Block::default())?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.array_areas(), []);
    Ok(())
}

#[test]
fn rectangle_that_covers_a_dynamic_array_removes_its_anchor() -> TestResult {
    let mut workbook = write_array()?;
    workbook.write_block(0, at(9, 0), at(12, 2), &Block::default())?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.dynamic_arrays(), []);
    Ok(())
}

/// A workbook with a 2x1 array at (10,0)-(11,0), and the result of a write that cuts it.
fn cut_array() -> Result<(Workbook, Result<(), EditError>), Box<dyn std::error::Error>> {
    let mut workbook = workbook()?;
    let cell = Cell {
        value: Value::Number(0.0),
        formula: Some(Formula::Text("1".to_owned())),
        stale: true,
    };
    let array = Block {
        cells: vec![(at(10, 0), cell.clone()), (at(11, 0), cell)],
        arrays: vec![(at(10, 0), at(11, 0), false)],
        ..Block::default()
    };
    workbook.write_block(0, at(10, 0), at(11, 0), &array)?;
    let refused = workbook.write_block(
        0,
        at(11, 0),
        at(12, 0),
        &Block {
            cells: vec![(at(11, 0), number(5.0))],
            ..Block::default()
        },
    );
    Ok((workbook, refused))
}

#[test]
fn rectangle_that_cuts_an_array_is_refused() -> TestResult {
    let (_, refused) = cut_array()?;
    assert_eq!(refused, Err(EditError::ArrayCut));
    Ok(())
}

#[test]
fn rectangle_that_cuts_an_array_keeps_the_array() -> TestResult {
    let (workbook, _) = cut_array()?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.array_areas().len(), 1);
    Ok(())
}

#[test]
fn rectangle_that_cuts_an_array_writes_none_of_its_cells() -> TestResult {
    let (workbook, _) = cut_array()?;
    assert_ne!(held(&workbook, 11, 0), Some(Value::Number(5.0)));
    Ok(())
}

#[test]
fn block_with_a_shared_formula_is_refused() -> TestResult {
    let mut workbook = workbook()?;
    let shared = Cell {
        value: Value::Empty,
        formula: Some(Formula::Shared { index: 0 }),
        stale: true,
    };
    let refused = workbook.write_block(
        0,
        at(0, 0),
        at(0, 0),
        &Block {
            cells: vec![(at(0, 0), shared)],
            ..Block::default()
        },
    );
    assert_eq!(refused, Err(EditError::SharedFormulas));
    Ok(())
}

#[test]
fn block_written_to_a_missing_sheet_is_refused() -> TestResult {
    let mut workbook = workbook()?;
    assert_eq!(
        workbook.write_block(3, at(0, 0), at(0, 0), &Block::default()),
        Err(EditError::NoSheet)
    );
    Ok(())
}

fn filtered_line_attrs() -> Result<Workbook, EditError> {
    use sheetrs_core::{LineAttrs, LineVisibility};
    let mut workbook = Workbook::new();
    workbook.add_sheet("S1", 0);
    let filtered = LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    };
    workbook.replace_column_attrs(0, 1, 2, &filtered)?;
    workbook.replace_row_attrs(0, 1, 2, &filtered)?;
    Ok(workbook)
}

#[test]
fn filtered_column_is_kept_hidden() -> Result<(), EditError> {
    use sheetrs_core::LineVisibility;
    let workbook = filtered_line_attrs()?;
    let sheet = workbook.sheets().next().ok_or(EditError::NoSheet)?;
    assert!(
        sheet
            .column_attrs()
            .all(|(_, _, attrs)| attrs.visibility == LineVisibility::Hidden)
    );
    Ok(())
}

#[test]
fn filtered_row_is_kept_filtered() -> Result<(), EditError> {
    use sheetrs_core::LineVisibility;
    let workbook = filtered_line_attrs()?;
    let sheet = workbook.sheets().next().ok_or(EditError::NoSheet)?;
    assert!(
        sheet
            .row_attrs()
            .all(|(_, _, attrs)| attrs.visibility == LineVisibility::Filtered)
    );
    Ok(())
}

#[test]
fn workbook_without_macros_gives_no_security_warning() {
    assert_eq!(Workbook::new().security_warning(), None);
}

#[test]
fn workbook_with_macros_gives_a_security_warning() {
    use sheetrs_core::{MacroKind, MacroModule, SecurityWarning};
    let mut workbook = Workbook::new();
    workbook.add_macro_module(MacroModule {
        kind: MacroKind::Basic,
        library: "Standard".to_owned(),
        name: "Module1".to_owned(),
    });
    assert_eq!(
        workbook.security_warning(),
        Some(SecurityWarning {
            title: "Macros disabled",
            message: "Macros are disabled due to the Macro Security settings.",
        })
    );
}
