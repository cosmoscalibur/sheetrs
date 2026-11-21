//! Defining and deleting names.

use sheetrs_core::{CellPos, CellRef, NamedExpression, Workbook};

use crate::{Error, NameRef};

/// Defines the name that `target` points at as `expression`, in the grammar of the workbook;
/// the formulas that used the name before it was defined are calculated again.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the sheet that scopes the name is not there,
/// [`Error::InvalidName`] when the name is not one `LibreOffice` accepts and
/// [`Error::NameExists`] when the scope already has the name, without regard to case.
pub(crate) fn add_name(
    workbook: &mut Workbook,
    target: &NameRef,
    expression: &str,
) -> Result<(), Error> {
    let scope = scope_of(workbook, target)?;
    if !is_valid(&target.name) {
        return Err(Error::InvalidName(target.name.clone()));
    }
    let lowered = target.name.to_lowercase();
    if workbook
        .names()
        .iter()
        .any(|other| other.scope == scope && other.name.to_lowercase() == lowered)
    {
        return Err(Error::NameExists(target.name.clone()));
    }
    workbook.define_name(NamedExpression {
        name: target.name.clone(),
        scope,
        expression: expression.to_owned(),
        hidden: false,
    });
    // Every formula may have used the name before it was defined.
    workbook.mark_formulas_stale();
    Ok(())
}

/// Whether `LibreOffice` accepts `name`: letters, digits, `_` and `?`, not starting with an ASCII
/// digit and not reading as a cell reference in A1 or R1C1.
fn is_valid(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return false;
    };
    let base = CellPos { row: 0, col: 0 };
    !first.is_ascii_digit()
        && name
            .chars()
            .all(|c| c.is_alphanumeric() || c == '_' || c == '?')
        && !matches!(name.to_ascii_lowercase().as_str(), "r" | "c")
        && CellRef::from_a1(name).is_err()
        && CellRef::from_r1c1(name, base).is_err()
}

fn scope_of(workbook: &Workbook, target: &NameRef) -> Result<Option<usize>, Error> {
    match &target.sheet {
        Some(sheet) => workbook
            .sheets()
            .position(|view| view.name() == sheet)
            .map(Some)
            .ok_or_else(|| Error::NoSuchSheet(sheet.clone())),
        None => Ok(None),
    }
}

/// Removes the name that `target` points at; the formulas that use it are calculated again and
/// read it as a name that is not defined.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the sheet that scopes the name is not there and
/// [`Error::NoSuchName`] when the scope has no such name.
pub(crate) fn delete_name(workbook: &mut Workbook, target: &NameRef) -> Result<(), Error> {
    let scope = scope_of(workbook, target)?;
    if !workbook.remove_name(&target.name, scope) {
        return Err(Error::NoSuchName(target.name.clone()));
    }
    // Every formula may use the name.
    workbook.mark_formulas_stale();
    Ok(())
}
