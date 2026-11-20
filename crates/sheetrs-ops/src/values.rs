//! Replacing formulas by the values they cache.

use sheetrs_core::{CellPos, Value, ValueRef, Workbook};

use crate::Error;
use crate::texts::unshare;

/// Replaces the formulas of the rectangle by their cached results, which have to be calculated.
pub(crate) fn to_values(
    workbook: &mut Workbook,
    sheet: &str,
    first: CellPos,
    last: CellPos,
) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let Some(view) = workbook.sheet(sheet) else {
        return Err(Error::NoSuchSheet(sheet.to_owned()));
    };
    let inside = |pos: CellPos| {
        (first.row..=last.row).contains(&pos.row) && (first.col..=last.col).contains(&pos.col)
    };
    // An array formula goes with the rectangle when all its cells are in it, and cuts the
    // operation when only some are.
    let mut dissolved = Vec::new();
    for (a, b) in view.array_areas() {
        let apart = b.row < first.row || a.row > last.row || b.col < first.col || a.col > last.col;
        if apart {
            continue;
        }
        if inside(*a) && inside(*b) {
            dissolved.push((*a, *b));
        } else {
            return Err(Error::ArrayFormula);
        }
    }
    let has_groups = view.has_shared_groups();
    let mut errors = Vec::new();
    let mut cleared = Vec::new();
    for (pos, cell) in view.cells_in(first, last) {
        if cell.formula.is_none() {
            continue;
        }
        if cell.stale {
            return Err(Error::NotCalculated);
        }
        if matches!(cell.value, ValueRef::Error(_)) {
            errors.push(pos);
        }
        cleared.push(pos);
    }
    if !cleared.is_empty() && has_groups {
        // The cells that stay must not depend on the text of one that becomes a value.
        unshare(workbook, index)?;
    }
    for pos in cleared {
        workbook.clear_formula(index, pos)?;
    }
    for (a, b) in dissolved {
        workbook.remove_array(index, a, b)?;
    }
    for pos in errors {
        // The oracle turns a formula that evaluates to an error into an empty text.
        workbook.set_result(index, pos, &Value::Text("".into()))?;
    }
    Ok(())
}
