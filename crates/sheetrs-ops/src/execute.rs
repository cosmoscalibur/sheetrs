//! Running a plan: the formulas are calculated before they are replaced by their values, and
//! after the operations that change what they read.

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::Workbook;

use crate::{Error, Operation, apply};

/// Applies `operations` in order to `workbook`, calculating the formulas that need it before the
/// first replacement by values and at the end; `now` is the moment that `TODAY` and `NOW` give.
///
/// # Errors
///
/// [`Error`] when an operation cannot be applied or the calculation fails.
pub fn execute(workbook: &mut Workbook, operations: &[Operation], now: Clock) -> Result<(), Error> {
    let options = Options { now, all: false };
    let mut calculated = false;
    for (index, operation) in operations.iter().enumerate() {
        if matches!(operation, Operation::ToValues { .. }) && !calculated {
            recalculate(workbook, options)?;
            calculated = true;
        }
        apply(workbook, operation).map_err(|cause| Error::Operation(index, Box::new(cause)))?;
        // An operation that changes what the formulas read makes the next replacement
        // calculate again.
        if matches!(
            operation,
            Operation::DeleteRows { .. }
                | Operation::DeleteColumns { .. }
                | Operation::AddRows { .. }
                | Operation::AddColumns { .. }
                | Operation::Clear { .. }
                | Operation::DeleteName { .. }
        ) {
            calculated = false;
        }
    }
    recalculate(workbook, options)?;
    Ok(())
}
