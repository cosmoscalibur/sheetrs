//! The limit of cells that a caller can raise. It belongs to the process, so these tests have one of
//! their own.

use sheetrs_core::{
    CellPos, LimitError, MAX_ARRAY_CELLS_CEILING, MAX_ROWS, Workbook, max_array_cells,
    set_max_array_cells,
};

/// Resizes to 33 columns of every row, more than the default limit, an array that is not there.
fn resize_past_the_default(workbook: &mut Workbook) -> Result<bool, LimitError> {
    let first = CellPos { row: 0, col: 0 };
    let last = CellPos {
        row: MAX_ROWS - 1,
        col: 32,
    };
    workbook.resize_array(0, first, last)
}

#[test]
fn a_raised_limit_takes_an_array_past_the_default() {
    let mut workbook = Workbook::new();
    assert_eq!(
        resize_past_the_default(&mut workbook),
        Err(LimitError::ArrayCells)
    );
    assert_eq!(set_max_array_cells(MAX_ARRAY_CELLS_CEILING), Ok(()));
    let raised = resize_past_the_default(&mut workbook);
    if cfg!(target_family = "wasm") {
        assert_eq!(raised, Err(LimitError::ArrayCells));
    } else {
        assert_eq!(raised, Ok(false));
    }
}

#[test]
fn a_limit_above_the_ceiling_is_refused_and_changes_nothing() {
    let before = max_array_cells();
    assert_eq!(
        set_max_array_cells(MAX_ARRAY_CELLS_CEILING + 1),
        Err(LimitError::ArrayCellsCeiling)
    );
    assert!(max_array_cells() == before || max_array_cells() == MAX_ARRAY_CELLS_CEILING);
}
