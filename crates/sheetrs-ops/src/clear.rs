//! Emptying the cells of a reference, without moving anything.

use sheetrs_core::{Value, Workbook};

use crate::reference::rectangle;
use crate::texts::unshare;
use crate::{Error, Reference, arrays};

/// Empties the numbers, dates, texts and formulas of the cells that `target` covers; the cells
/// that follow stay where they are and the formulas that read the emptied cells are calculated
/// again.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the sheet is not there, [`Error::ArrayFormula`] when the
/// rectangle cuts an array formula and [`Error::UnsupportedReference`] for a defined name.
pub(crate) fn clear(workbook: &mut Workbook, target: &Reference) -> Result<(), Error> {
    let Some((sheet, first, last)) = rectangle(target)? else {
        return Ok(());
    };
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
    let Some(view) = workbook.sheet(&sheet) else {
        return Err(Error::NoSuchSheet(sheet));
    };
    let dissolved = arrays::inside(&view, first, last)?;
    let has_groups = view.has_shared_groups();
    let mut formulas = false;
    let mut cells = Vec::new();
    for (pos, cell) in view.cells_in(first, last) {
        formulas |= cell.formula.is_some();
        cells.push(pos);
    }
    if cells.is_empty() {
        return Ok(());
    }
    // A formula of the range may be the anchor that carries the text of a shared group, or a
    // member of one, so the cells that stay get their own text first.
    if formulas && has_groups {
        unshare(workbook, index)?;
    }
    for pos in cells {
        workbook.clear_formula(index, pos)?;
        workbook.set_result(index, pos, &Value::Empty)?;
    }
    for (a, b) in dissolved {
        workbook.remove_array(index, a, b)?;
    }
    // The formulas of every sheet may read what was emptied.
    workbook.mark_formulas_stale();
    Ok(())
}
