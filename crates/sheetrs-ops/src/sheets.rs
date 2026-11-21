//! Adding, moving, hiding and showing sheets.

use sheetrs_core::{Visibility, Workbook};

use crate::Error;

/// Hides the sheet called `sheet`. A sheet that is the only one shown stays shown, as in the
/// oracle, which ignores the request without an error.
pub(crate) fn hide_sheet(workbook: &mut Workbook, sheet: &str) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let others_shown = workbook
        .sheets()
        .enumerate()
        .any(|(other, view)| other != index && view.visibility() == Visibility::Visible);
    if others_shown {
        workbook.set_sheet_visibility(index, Visibility::Hidden)?;
    }
    Ok(())
}

/// Shows the sheet called `sheet`, whether it was hidden or very hidden.
pub(crate) fn show_sheet(workbook: &mut Workbook, sheet: &str) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    workbook.set_sheet_visibility(index, Visibility::Visible)?;
    Ok(())
}

/// Adds an empty sheet called `name` at `position`, or last when `position` is beyond the last.
/// Every formula is calculated again, as the oracle does.
pub(crate) fn add_sheet(workbook: &mut Workbook, name: &str, position: usize) -> Result<(), Error> {
    if !is_valid_sheet_name(name) {
        return Err(Error::InvalidSheetName(name.to_owned()));
    }
    let lowered = name.to_lowercase();
    if workbook
        .sheets()
        .any(|view| view.name().to_lowercase() == lowered)
    {
        return Err(Error::SheetExists(name.to_owned()));
    }
    workbook.add_sheet(name, position);
    workbook.mark_formulas_stale();
    Ok(())
}

/// Whether `LibreOffice` accepts `name` for a sheet: not empty, without `/ [ : ? * \` and not
/// starting with an apostrophe.
fn is_valid_sheet_name(name: &str) -> bool {
    !name.is_empty() && !name.starts_with('\'') && !name.contains(['/', '[', ':', '?', '*', '\\'])
}

/// Moves the sheet called `sheet` so that it ends at `position`, or last when `position` is
/// beyond the last. Every formula is calculated again, as the oracle does.
pub(crate) fn move_sheet(
    workbook: &mut Workbook,
    sheet: &str,
    position: usize,
) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    workbook.move_sheet(index, position)?;
    workbook.mark_formulas_stale();
    Ok(())
}
