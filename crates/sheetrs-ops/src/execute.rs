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
    run(
        workbook,
        operations,
        now,
        clipboard,
        &mut Selection::new(),
        &mut Stats::default(),
    )
}

/// Like [`execute_with`], with the selection the plan starts with and leaves for the caller, and
/// the counts of what the run did.
///
/// # Errors
///
/// The same as [`execute`].
pub fn execute_in(
    workbook: &mut Workbook,
    operations: &[Operation],
    now: Clock,
    clipboard: &Clipboard,
    selection: &mut Selection,
) -> Result<Stats, Error> {
    let mut stats = Stats::default();
    run(workbook, operations, now, clipboard, selection, &mut stats)?;
    Ok(stats)
}

/// What a run did, to compare plans that leave the same workbook.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Stats {
    /// The operations applied.
    pub operations: usize,
    /// The operations that move cells and write the formulas again: each is a pass over the
    /// formulas of the workbook.
    pub rewrites: usize,
    /// The calculations run, each a pass that finds what is due.
    pub calculations: usize,
    /// The formulas calculated, counted over every calculation.
    pub calculated: usize,
    /// The formulas that read themselves, counted over every calculation. A result that depends
    /// on how many times a loop was calculated is not the same for plans that calculate a
    /// different number of times.
    pub circular: usize,
}

/// Whether `operation` changes what the formulas read, or marks them stale, so that the next
/// operation that reads their results calculates first.
pub(crate) fn dirties(operation: &Operation) -> bool {
    matches!(
        operation,
        Operation::DeleteRows { .. }
            | Operation::DeleteColumns { .. }
            | Operation::DeleteRowRuns { .. }
            | Operation::DeleteColumnRuns { .. }
            | Operation::AddRows { .. }
            | Operation::AddColumns { .. }
            | Operation::Clear { .. }
            | Operation::ClearSelected
            | Operation::FindReplace { .. }
            | Operation::Cut { .. }
            | Operation::Paste { .. }
            | Operation::PasteSpecial { .. }
            | Operation::HideRows { .. }
            | Operation::ShowRows { .. }
            | Operation::DeleteName { .. }
            | Operation::AddName { .. }
            | Operation::RenameName { .. }
            | Operation::AddSheet { .. }
            | Operation::DuplicateSheet { .. }
            | Operation::MoveSheet { .. }
            | Operation::DeleteSheet { .. }
    )
}

/// Whether `operation` moves lines and writes the formulas again.
fn rewrites(operation: &Operation) -> bool {
    matches!(
        operation,
        Operation::DeleteRows { .. }
            | Operation::DeleteColumns { .. }
            | Operation::DeleteRowRuns { .. }
            | Operation::DeleteColumnRuns { .. }
            | Operation::AddRows { .. }
            | Operation::AddColumns { .. }
    )
}

/// Runs `operations` as [`execute_with`] does, with the selection `selection` and the counts
/// `stats` that the caller keeps, so that two plans can be compared by what they leave.
///
/// # Errors
///
/// The same as [`execute`].
pub(crate) fn run(
    workbook: &mut Workbook,
    operations: &[Operation],
    now: Clock,
    clipboard: &Clipboard,
    selection: &mut Selection,
    stats: &mut Stats,
) -> Result<(), Error> {
    let options = Options { now, all: false };
    let mut calculated = false;
    let calculate = |workbook: &mut Workbook, options: Options, stats: &mut Stats| {
        let report = recalculate(workbook, options)?;
        stats.calculations += 1;
        stats.calculated += report.calculated;
        stats.circular += report.circular;
        Ok::<(), Error>(())
    };
    for (index, operation) in operations.iter().enumerate() {
        if matches!(
            operation,
            Operation::ToValues { .. }
                | Operation::ToValuesSelected
                | Operation::Find { .. }
                | Operation::FindReplace { .. }
        ) && !calculated
        {
            calculate(workbook, options, stats)?;
            calculated = true;
        }
        apply_in(workbook, operation, selection, clipboard)
            .map_err(|cause| Error::Operation(index, Box::new(cause)))?;
        stats.operations += 1;
        stats.rewrites += usize::from(rewrites(operation));
        // An operation that changes what the formulas read makes the next replacement
        // calculate again, and so does a replacement, which flags the formulas that read the cells
        // it converts.
        if dirties(operation)
            || matches!(
                operation,
                Operation::ToValues { .. } | Operation::ToValuesSelected
            )
        {
            calculated = false;
        }
        if matches!(
            operation,
            Operation::Calculate { .. } | Operation::CalculateAll { .. }
        ) {
            calculated = true;
        }
    }
    calculate(workbook, options, stats)
}
