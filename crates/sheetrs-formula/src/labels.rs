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

/// The cells that hold `name` as a text (the case does not matter) in the sheet at index `sheet`, and the
/// one nearest to `cell` by rows and columns taken together, the first of those that are equally near by
/// column.
fn find_labels(
    workbook: &Workbook,
    sheet: usize,
    cell: CellPos,
    name: &str,
) -> Option<(CellPos, Vec<CellPos>)> {
    let wanted = unquoted(name).to_lowercase();
    let view = workbook.sheets().nth(sheet)?;
    let mut nearest: Option<(u64, CellPos)> = None;
    let mut holders = Vec::new();
    for (pos, held) in view.cells_by_column() {
        let ValueRef::Text(text) = held.value else {
            continue;
        };
        if text.to_lowercase() != wanted {
            continue;
        }
        holders.push(pos);
        let distance =
            u64::from(pos.row.abs_diff(cell.row)) + u64::from(pos.col.abs_diff(cell.col));
        if nearest.is_none_or(|(best, _)| distance < best) {
            nearest = Some((distance, pos));
        }
    }
    nearest.map(|(_, label)| (label, holders))
}

/// What a name that is a label stands for in a formula.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Label {
    /// The cells of the column or the row of the label.
    Cells(Resolved),
    /// No cell: the label is the last of its line, or the formula is the only cell of it.
    Nothing,
}

/// What `label` stands for in a formula at `cell`: the column below it when a number or a formula is right under it, and the
/// row to its right otherwise, each to the end of the sheet. The formula is not one of the cells it reads: when it
/// is in the column or the row, the cells before it are read, and the cells after it when there are none before.
fn find_area(workbook: &Workbook, sheet: usize, label: CellPos, cell: CellPos) -> Option<Label> {
    let view = workbook.sheets().nth(sheet)?;
    let below = view.get(CellPos {
        row: label.row.checked_add(1)?,
        col: label.col,
    });
    let down = below
        .is_some_and(|held| held.formula.is_some() || matches!(held.value, ValueRef::Number(_)));
    let (rows, columns) = if down {
        ((label.row + 1, MAX_ROWS - 1), (label.col, label.col))
    } else {
        ((label.row, label.row), (label.col + 1, MAX_COLS - 1))
    };
    // The line of cells that the label names, as its first and last place along it.
    let (first, last, at) = if down {
        (rows.0, rows.1, cell.row)
    } else {
        (columns.0, columns.1, cell.col)
    };
    let along = |first: u32, last: u32| {
        if first > last {
            return Label::Nothing;
        }
        let (rows, columns) = if down {
            ((first, last), columns)
        } else {
            (rows, (first, last))
        };
        Label::Cells(Resolved {
            sheets: (sheet, sheet),
            rows,
            columns,
        })
    };
    let inside = if down {
        cell.col == label.col
    } else {
        cell.row == label.row
    } && (first..=last).contains(&at);
    Some(if !inside {
        along(first, last)
    } else if at > first {
        along(first, at - 1)
    } else {
        along(at + 1, last)
    })
}

/// The cells that `name` stands for in a formula at `cell` of the sheet at index `sheet`, when the document
/// looks up labels and a cell of the sheet holds `name` as a text (the case does not matter): the label that is
/// nearest to the formula by rows and columns taken together, the first of those that are equally near
/// by column. A label with a number or a formula under it names the column below it, and any other label names the
/// row to its right, each to the end of the sheet, without the cell of the formula (see [`Label`]).
#[must_use]
pub fn find_label(workbook: &Workbook, sheet: usize, cell: CellPos, name: &str) -> Option<Label> {
    if workbook.config().label_lookup == sheetrs_core::LabelLookup::Off {
        return None;
    }
    let (label, _) = find_labels(workbook, sheet, cell, name)?;
    find_area(workbook, sheet, label, cell)
}

/// The cells that a formula reads through the names that are labels.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct LabelReads {
    /// What each label stands for.
    pub areas: Vec<Resolved>,
    /// The cells that decide what the labels stand for without being read: the cells that hold the name as a text,
    /// which decide which one is the nearest, and the cell under the nearest, which decides whether it names a column
    /// or a row.
    pub places: Vec<Resolved>,
}

/// The cells that a formula at `cell` of the sheet at index `sheet` reads through the names of `expression` that
/// are labels.
#[must_use]
pub fn find_label_reads(
    workbook: &Workbook,
    sheet: usize,
    cell: CellPos,
    expression: &Expr,
) -> LabelReads {
    let mut found = LabelReads::default();
    if workbook.config().label_lookup == sheetrs_core::LabelLookup::Off {
        return found;
    }
    crate::leaves::visit(expression, &mut |kind| {
        let Kind::Name {
            text,
            defined: false,
        } = kind
        else {
            return;
        };
        let Some((label, holders)) = find_labels(workbook, sheet, cell, text) else {
            return;
        };
        let at = |pos: CellPos| Resolved {
            sheets: (sheet, sheet),
            rows: (pos.row, pos.row),
            columns: (pos.col, pos.col),
        };
        if let Some(Label::Cells(area)) = find_area(workbook, sheet, label, cell) {
            found.areas.push(area);
        }
        found.places.extend(holders.into_iter().map(at));
        if let Some(row) = label.row.checked_add(1) {
            found.places.push(at(CellPos {
                row,
                col: label.col,
            }));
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
