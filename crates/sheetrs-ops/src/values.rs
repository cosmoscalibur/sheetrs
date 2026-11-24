//! Replacing formulas by the values they cache.

use sheetrs_calc::Session;
use sheetrs_core::{CellPos, Value, ValueRef, Workbook};

use crate::texts::unshare;
use crate::{Error, arrays};

/// What a replacement by values will change, found before anything changes.
pub(crate) struct Prepared {
    index: usize,
    first: CellPos,
    last: CellPos,
    has_groups: bool,
    cleared: Vec<CellPos>,
    errors: Vec<CellPos>,
    dissolved: Vec<(CellPos, CellPos)>,
}

/// Finds what replacing the formulas of the rectangle by their cached results will change; the
/// formulas have to be calculated.
pub(crate) fn prepare(
    workbook: &Workbook,
    sheet: &str,
    first: CellPos,
    last: CellPos,
) -> Result<Prepared, Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let Some(view) = workbook.sheet(sheet) else {
        return Err(Error::NoSuchSheet(sheet.to_owned()));
    };
    // An array formula goes with the rectangle when all its cells are in it, and cuts the
    // operation when only some are.
    let dissolved = arrays::inside(&view, first, last)?;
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
    Ok(Prepared {
        index,
        first,
        last,
        has_groups: view.has_shared_groups(),
        cleared,
        errors,
        dissolved,
    })
}

/// Replaces the formulas that `prepared` found by their values, and flags stale the formulas that
/// read them. Gives whether any formula became a value: when none did, nothing changed.
pub(crate) fn run(
    workbook: &mut Workbook,
    prepared: Prepared,
    session: &mut Session,
) -> Result<bool, Error> {
    let Prepared {
        index,
        first,
        last,
        has_groups,
        cleared,
        errors,
        dissolved,
    } = prepared;
    if !cleared.is_empty() && has_groups {
        // The cells that stay must not depend on the text of one that becomes a value.
        unshare(workbook, index)?;
    }
    // The cells of the rectangle tell the formulas that read them that they changed, whether they
    // were formulas or not, and those are calculated again with the ones that read them in turn.
    let readers = if cleared.is_empty() {
        Vec::new()
    } else {
        session.formulas_that_read(workbook, index, first, last)
    };
    for pos in &cleared {
        workbook.clear_formula(index, *pos)?;
    }
    let converted_any = !cleared.is_empty();
    let converted: std::collections::HashSet<CellPos> = cleared.iter().copied().collect();
    for (sheet, pos) in readers {
        if sheet != index || !converted.contains(&pos) {
            workbook.mark_formula_stale(sheet, pos)?;
        }
    }
    for (a, b) in dissolved {
        workbook.remove_array(index, a, b)?;
    }
    for pos in errors {
        // The oracle turns a formula that evaluates to an error into an empty text.
        workbook.set_result(index, pos, &Value::Text("".into()))?;
    }
    Ok(converted_any)
}

/// Replaces the formulas of the rectangle by their cached results, which have to be calculated.
pub(crate) fn to_values(
    workbook: &mut Workbook,
    sheet: &str,
    first: CellPos,
    last: CellPos,
) -> Result<(), Error> {
    to_values_in(workbook, sheet, first, last, &mut Session::new()).map(|_| ())
}

/// Like [`to_values`], over several rectangles of the sheet.
pub(crate) fn to_values_ranges(
    workbook: &mut Workbook,
    sheet: &str,
    ranges: &[(CellPos, CellPos)],
) -> Result<(), Error> {
    to_values_ranges_in(workbook, sheet, ranges, &mut Session::new()).map(|_| ())
}

/// Like [`to_values`], reading the dependencies of the formulas through `session`. Gives whether
/// any formula became a value.
pub(crate) fn to_values_in(
    workbook: &mut Workbook,
    sheet: &str,
    first: CellPos,
    last: CellPos,
    session: &mut Session,
) -> Result<bool, Error> {
    let prepared = prepare(workbook, sheet, first, last)?;
    run(workbook, prepared, session)
}

/// Replaces the formulas of several rectangles of one sheet by the values they cache, all
/// checked before any changes, as [`crate::Selection`] does. Gives whether any formula became a
/// value.
pub(crate) fn to_values_ranges_in(
    workbook: &mut Workbook,
    sheet: &str,
    ranges: &[(CellPos, CellPos)],
    session: &mut Session,
) -> Result<bool, Error> {
    let prepared = ranges
        .iter()
        .map(|(first, last)| prepare(workbook, sheet, *first, *last))
        .collect::<Result<Vec<_>, _>>()?;
    let mut converted = false;
    for one in prepared {
        converted |= run(workbook, one, session)?;
    }
    Ok(converted)
}
