//! The style that a cell of the General format takes with the number format of what is typed into
//! it: the one the cell has, with that format.

use sheetrs_core::{CellPos, Workbook};

/// Gives the cell at `pos` of the sheet at index `sheet` the number format `code` when it has the
/// General one.
pub(crate) fn give_format(workbook: &mut Workbook, sheet: usize, pos: CellPos, code: &str) {
    if workbook.number_format_of(sheet, pos) != "General" {
        return;
    }
    let base = workbook
        .sheets()
        .nth(sheet)
        .and_then(|view| view.style_at(pos));
    let number = workbook.derived_style(base, code);
    workbook.set_cell_style(sheet, pos, number);
}
