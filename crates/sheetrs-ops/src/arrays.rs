//! The array formulas that a rectangle covers.

use sheetrs_core::{CellPos, SheetView};

use crate::Error;

/// The outcome of a command of the cells whose rectangle cuts an array formula, which the office
/// leaves without effect and without an exception: `None`. `Clear`, `ToValues`, `Cut` and `Paste`
/// are those commands.
pub(crate) fn ignore_array_cut<T>(result: Result<T, Error>) -> Result<Option<T>, Error> {
    match result {
        Err(Error::ArrayFormula) => Ok(None),
        other => other.map(Some),
    }
}

/// The array formulas that lie wholly inside the rectangle from `first` to `last`, which an
/// operation on the rectangle takes with it.
///
/// # Errors
///
/// [`Error::ArrayFormula`] when the rectangle cuts an array formula.
pub(crate) fn inside(
    view: &SheetView<'_>,
    first: CellPos,
    last: CellPos,
) -> Result<Vec<(CellPos, CellPos)>, Error> {
    let covers = |pos: CellPos| {
        (first.row..=last.row).contains(&pos.row) && (first.col..=last.col).contains(&pos.col)
    };
    let mut taken = Vec::new();
    for (a, b) in view.array_areas() {
        let apart = b.row < first.row || a.row > last.row || b.col < first.col || a.col > last.col;
        if apart {
            continue;
        }
        if covers(*a) && covers(*b) {
            taken.push((*a, *b));
        } else {
            return Err(Error::ArrayFormula);
        }
    }
    Ok(taken)
}

/// The rectangle that a copy of the rectangle from `first` to `last` takes: it grows to hold the
/// whole of every array formula whose first cell is in it, and the one that grows takes in the
/// arrays whose first cell it then holds.
pub(crate) fn grown(view: &SheetView<'_>, first: CellPos, last: CellPos) -> (CellPos, CellPos) {
    let (mut first, mut last) = (first, last);
    loop {
        let before = (first, last);
        for (a, b) in view.array_areas() {
            let anchored =
                (first.row..=last.row).contains(&a.row) && (first.col..=last.col).contains(&a.col);
            if anchored {
                first = CellPos {
                    row: first.row.min(a.row),
                    col: first.col.min(a.col),
                };
                last = CellPos {
                    row: last.row.max(b.row),
                    col: last.col.max(b.col),
                };
            }
        }
        if (first, last) == before {
            return (first, last);
        }
    }
}

/// The areas of some array formulas, from the first cell to the last of each.
pub(crate) type Areas = Vec<(CellPos, CellPos)>;

/// The array formulas that a copy of the rectangle from `first` to `last` takes and the ones whose
/// cells it leaves out: an array that lies wholly inside is taken, and one that the rectangle
/// cuts is left out whole. `grown` makes the rectangle that holds the whole of the arrays that
/// are taken.
pub(crate) fn copied(view: &SheetView<'_>, first: CellPos, last: CellPos) -> (Areas, Areas) {
    let covers = |pos: CellPos| {
        (first.row..=last.row).contains(&pos.row) && (first.col..=last.col).contains(&pos.col)
    };
    let (mut taken, mut left) = (Vec::new(), Vec::new());
    for (a, b) in view.array_areas() {
        let apart = b.row < first.row || a.row > last.row || b.col < first.col || a.col > last.col;
        if apart {
            continue;
        }
        if covers(*a) && covers(*b) {
            taken.push((*a, *b));
        } else {
            left.push((*a, *b));
        }
    }
    (taken, left)
}
