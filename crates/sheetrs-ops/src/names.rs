//! Deleting a defined name.

use sheetrs_core::Workbook;

use crate::{Error, NameRef};

/// Removes the name that `target` points at; the formulas that use it are calculated again and
/// read it as a name that is not defined.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the sheet that scopes the name is not there and
/// [`Error::NoSuchName`] when the scope has no such name.
pub(crate) fn delete_name(workbook: &mut Workbook, target: &NameRef) -> Result<(), Error> {
    let scope = match &target.sheet {
        Some(sheet) => Some(
            workbook
                .sheets()
                .position(|view| view.name() == sheet)
                .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?,
        ),
        None => None,
    };
    if !workbook.remove_name(&target.name, scope) {
        return Err(Error::NoSuchName(target.name.clone()));
    }
    // Every formula may use the name.
    workbook.mark_formulas_stale();
    Ok(())
}
