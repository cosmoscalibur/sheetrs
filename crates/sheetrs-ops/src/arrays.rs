//! The array formulas that a rectangle covers.

use sheetrs_core::{CellPos, SheetView};

use crate::Error;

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
