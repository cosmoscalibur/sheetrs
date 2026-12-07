//! A name that no defined name answers to, read as the text of a label of a row or a column.

use std::cell::RefCell;

use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, ValueRef, Workbook};

use crate::ast::{Expr, Kind};
use crate::resolve::Resolved;

/// The name as it is compared: without the single quotes that hold a name with spaces.
fn unquoted(name: &str) -> String {
    name.strip_prefix('\'')
        .and_then(|rest| rest.strip_suffix('\''))
        .map_or_else(|| name.to_owned(), |inner| inner.replace("''", "'"))
}

/// The cells that `name` stands for in a formula at `cell` of the sheet at index `sheet`, when the document
/// looks up labels and a cell of the sheet holds `name` as a text (the case does not matter): the label that is
/// nearest to the formula by rows and columns taken together, the first of those that are equally near
/// by column. A label with a number under it names the column below it, and any other label names the
/// row to its right, each to the end of the sheet.
#[must_use]
pub fn find_label(
    workbook: &Workbook,
    sheet: usize,
    cell: CellPos,
    name: &str,
) -> Option<Resolved> {
    if workbook.config().label_lookup == sheetrs_core::LabelLookup::Off {
        return None;
    }
    let wanted = unquoted(name).to_lowercase();
    let view = workbook.sheets().nth(sheet)?;
    let mut nearest: Option<(u64, CellPos)> = None;
    for (pos, held) in view.cells_by_column() {
        let ValueRef::Text(text) = held.value else {
            continue;
        };
        if text.to_lowercase() != wanted {
            continue;
        }
        let distance =
            u64::from(pos.row.abs_diff(cell.row)) + u64::from(pos.col.abs_diff(cell.col));
        if nearest.is_none_or(|(best, _)| distance < best) {
            nearest = Some((distance, pos));
        }
    }
    let (_, label) = nearest?;
    let below = view.get(CellPos {
        row: label.row.checked_add(1)?,
        col: label.col,
    });
    if below.is_some_and(|held| matches!(held.value, ValueRef::Number(_))) {
        (label.row + 1 < MAX_ROWS).then_some(Resolved {
            sheets: (sheet, sheet),
            rows: (label.row + 1, MAX_ROWS - 1),
            columns: (label.col, label.col),
        })
    } else {
        (label.col + 1 < MAX_COLS).then_some(Resolved {
            sheets: (sheet, sheet),
            rows: (label.row, label.row),
            columns: (label.col + 1, MAX_COLS - 1),
        })
    }
}

/// The cells that the names of `expression` that are labels stand for, for the formula at `cell` of the
/// sheet at index `sheet`.
#[must_use]
pub fn label_areas(
    workbook: &Workbook,
    sheet: usize,
    cell: CellPos,
    expression: &Expr,
) -> Vec<Resolved> {
    let mut found = Vec::new();
    if workbook.config().label_lookup == sheetrs_core::LabelLookup::Off {
        return found;
    }
    crate::leaves::visit(expression, &mut |kind| {
        if let Kind::Name {
            text,
            defined: false,
        } = kind
            && let Some(area) = find_label(workbook, sheet, cell, text)
        {
            found.push(area);
        }
    });
    found
}

thread_local! {
    /// The rectangles that the labels of the formula being calculated stood for.
    static READ: RefCell<Vec<Resolved>> = const { RefCell::new(Vec::new()) };
}

/// Starts a formula: no label was read yet.
pub(crate) fn forget() {
    READ.with(|read| read.borrow_mut().clear());
}

/// Notes that `area` is what a label stood for, so that a single value read from it where the formula is
/// outside it is `#REF!`.
pub(crate) fn mark(area: Resolved) {
    READ.with(|read| read.borrow_mut().push(area));
}

/// Whether `area` is what a label of the formula being calculated stood for.
pub(crate) fn is_read(area: &Resolved) -> bool {
    READ.with(|read| read.borrow().contains(area))
}
