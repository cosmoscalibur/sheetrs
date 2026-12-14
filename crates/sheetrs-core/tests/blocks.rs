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

#[test]
fn a_block_replaces_only_its_rectangle() -> TestResult {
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
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let held = |row, col| sheet.get(at(row, col)).map(|cell| cell.to_cell().value);
    assert_eq!(held(0, 1), Some(Value::Number(20.0)));
    assert_eq!(held(0, 0), Some(Value::Empty));
    assert_eq!(held(1, 0), Some(Value::Empty));
    assert_eq!(held(5, 5), Some(Value::Number(9.0)));
    let styles: Vec<_> = sheet
        .styled_cells()
        .map(|(pos, style)| (pos.row, pos.col, style))
        .collect();
    assert_eq!(styles, vec![(0, 1, 9), (1, 1, 9), (2, 0, 8)]);
    assert!(sheet.rich_text(at(1, 0)).is_none());
    Ok(())
}

#[test]
fn a_rectangle_that_covers_an_array_takes_it_whole() -> TestResult {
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
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.array_areas(), &[(at(10, 0), at(11, 1))]);
    assert_eq!(sheet.dynamic_arrays(), &[at(10, 0)]);
    workbook.write_block(0, at(9, 0), at(12, 2), &Block::default())?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.array_areas(), []);
    assert_eq!(sheet.dynamic_arrays(), []);
    Ok(())
}

#[test]
fn a_rectangle_that_cuts_an_array_changes_nothing() -> TestResult {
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
    assert_eq!(refused, Err(EditError::ArrayCut));
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.array_areas().len(), 1);
    assert_ne!(
        sheet.get(at(11, 0)).map(|cell| cell.to_cell().value),
        Some(Value::Number(5.0))
    );
    Ok(())
}

#[test]
fn a_block_with_a_shared_formula_is_refused() -> TestResult {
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
    assert_eq!(
        workbook
            .write_block(3, at(0, 0), at(0, 0), &Block::default())
            .unwrap_err(),
        EditError::NoSheet
    );
    Ok(())
}

#[test]
fn a_filtered_column_is_kept_hidden() -> Result<(), sheetrs_core::EditError> {
    use sheetrs_core::{LineAttrs, LineVisibility, Workbook};
    let mut workbook = Workbook::new();
    workbook.add_sheet("S1", 0);
    let filtered = LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    };
    workbook.replace_column_attrs(0, 1, 2, &filtered)?;
    workbook.replace_row_attrs(0, 1, 2, &filtered)?;
    let sheet = workbook
        .sheets()
        .next()
        .ok_or(sheetrs_core::EditError::NoSheet)?;
    assert!(
        sheet
            .column_attrs()
            .all(|(_, _, attrs)| attrs.visibility == LineVisibility::Hidden)
    );
    assert!(
        sheet
            .row_attrs()
            .all(|(_, _, attrs)| attrs.visibility == LineVisibility::Filtered)
    );
    Ok(())
}

#[test]
fn a_workbook_with_macros_gives_a_security_warning() {
    use sheetrs_core::{MacroKind, MacroModule, SecurityWarning};
    let mut workbook = Workbook::new();
    assert_eq!(workbook.security_warning(), None);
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
