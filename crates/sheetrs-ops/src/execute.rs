//! Running a plan: the formulas are calculated before they are replaced by their values, and
//! after the operations that change what they read.

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::Workbook;

use crate::{Clipboard, Error, Operation, Selection, apply_in};

/// Applies `operations` in order to `workbook`, calculating the formulas that need it before the
/// first replacement by values and at the end; `now` is the moment that `TODAY` and `NOW` give,
/// except for the [`Operation::Calculate`] and [`Operation::CalculateAll`] of the plan, which
/// carry their own. `Copy`, `Cut` and `Paste` use [`Clipboard::global`], which lives as long as
/// the process: what a plan copies is still there for the next plan, of any workbook. Plans that
/// run at the same time use [`execute_with`] with [`Clipboard::new`].
///
/// # Errors
///
/// [`Error`] when an operation cannot be applied or the calculation fails.
pub fn execute(workbook: &mut Workbook, operations: &[Operation], now: Clock) -> Result<(), Error> {
    execute_with(workbook, operations, now, &Clipboard::global())
}

/// Like [`execute`], with `clipboard` in place of [`Clipboard::global`]: a plan that must not
/// share its clipboard with any other uses [`Clipboard::new`].
///
/// # Errors
///
/// The same as [`execute`].
pub fn execute_with(
    workbook: &mut Workbook,
    operations: &[Operation],
    now: Clock,
    clipboard: &Clipboard,
) -> Result<(), Error> {
    let options = Options { now, all: false };
    let mut calculated = false;
    let mut selection = Selection::new();
    for (index, operation) in operations.iter().enumerate() {
        if matches!(
            operation,
            Operation::ToValues { .. }
                | Operation::ToValuesSelected
                | Operation::Find { .. }
                | Operation::FindReplace { .. }
        ) && !calculated
        {
            recalculate(workbook, options)?;
            calculated = true;
        }
        apply_in(workbook, operation, &mut selection, clipboard)
            .map_err(|cause| Error::Operation(index, Box::new(cause)))?;
        // An operation that changes what the formulas read makes the next replacement
        // calculate again.
        if matches!(
            operation,
            Operation::DeleteRows { .. }
                | Operation::DeleteColumns { .. }
                | Operation::AddRows { .. }
                | Operation::AddColumns { .. }
                | Operation::Clear { .. }
                | Operation::ClearSelected
                | Operation::FindReplace { .. }
                | Operation::Cut { .. }
                | Operation::Paste { .. }
                | Operation::HideRows { .. }
                | Operation::ShowRows { .. }
                | Operation::DeleteName { .. }
                | Operation::AddName { .. }
                | Operation::RenameName { .. }
                | Operation::AddSheet { .. }
                | Operation::DuplicateSheet { .. }
                | Operation::MoveSheet { .. }
                | Operation::DeleteSheet { .. }
        ) {
            calculated = false;
        }
        if matches!(
            operation,
            Operation::Calculate { .. } | Operation::CalculateAll { .. }
        ) {
            calculated = true;
        }
    }
    recalculate(workbook, options)?;
    Ok(())
}
