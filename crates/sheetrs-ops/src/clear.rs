//! Emptying the cells of a reference, without moving anything.

use sheetrs_core::{CellPos, Value, Workbook};

use crate::reference::located;
use crate::texts::unshare;
use crate::{Error, Reference, arrays};

/// What emptying a reference will change, found before anything changes.
pub(crate) struct Prepared {
    index: usize,
    first: CellPos,
    last: CellPos,
    has_groups: bool,
    formulas: bool,
    cells: Vec<CellPos>,
    dissolved: Vec<(CellPos, CellPos)>,
}

/// Finds what emptying the cells that `target` covers will change; `None` when it covers no
/// cell.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the sheet is not there, [`Error::ArrayFormula`] when the
/// rectangle cuts an array formula, and for a defined name [`Error::NoSuchName`] when it is not
/// defined and [`Error::NotARange`] when it does not point at a range.
pub(crate) fn prepare(workbook: &Workbook, target: &Reference) -> Result<Option<Prepared>, Error> {
    let Some((sheet, first, last)) = located(workbook, target)? else {
        return Ok(None);
    };
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
    let Some(view) = workbook.sheet(&sheet) else {
        return Err(Error::NoSuchSheet(sheet));
    };
    let dissolved = arrays::inside(&view, first, last)?;
    let mut formulas = false;
    let mut cells = Vec::new();
    for (pos, cell) in view.cells_in(first, last) {
        formulas |= cell.formula.is_some();
        cells.push(pos);
    }
    Ok(Some(Prepared {
        index,
        first,
        last,
        has_groups: view.has_shared_groups(),
        formulas,
        cells,
        dissolved,
    }))
}

/// Empties the cells that `prepared` found and marks the formulas that read them to calculate again.
pub(crate) fn run(workbook: &mut Workbook, prepared: Prepared) -> Result<(), Error> {
    let Prepared {
        index,
        first,
        last,
        has_groups,
        formulas,
        cells,
        dissolved,
    } = prepared;
    if cells.is_empty() {
        return Ok(());
    }
    // A formula of the range may be the anchor that carries the text of a shared group, or a
    // member of one, so the cells that stay get their own text first.
    if formulas && has_groups {
        unshare(workbook, index)?;
    }
    // The formulas that read a cell of the rectangle are calculated again, and those that read them.
    let readers = sheetrs_calc::formulas_that_read(workbook, index, first, last);
    for pos in cells {
        workbook.clear_formula(index, pos)?;
        workbook.set_result(index, pos, &Value::Empty)?;
    }
    for (a, b) in dissolved {
        workbook.remove_array(index, a, b)?;
    }
    for (sheet, pos) in readers {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    Ok(())
}

/// Empties the numbers, dates, texts and formulas of the cells that `target` covers; the cells
/// that follow stay where they are and the formulas that read the emptied cells are calculated
/// again.
///
/// # Errors
///
/// The same as [`prepare`].
pub(crate) fn clear(workbook: &mut Workbook, target: &Reference) -> Result<(), Error> {
    match prepare(workbook, target)? {
        Some(prepared) => run(workbook, prepared),
        None => Ok(()),
    }
}
