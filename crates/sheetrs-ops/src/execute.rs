//! Running a plan: the planner fuses what can be fused, and the formulas are calculated before
//! they are replaced by their values and after the operations that change what they read.

use sheetrs_calc::{Clock, Options, Session};
use sheetrs_core::Workbook;

use crate::{Clipboard, Error, Operation, Selection, apply_in, optimize, rows, values};

/// Plans `operations` and applies the plan to `workbook`, calculating the formulas that need it
/// before the first replacement by values and at the end; `now` is the moment that `TODAY` and
/// `NOW` give, except for the [`Operation::Calculate`] and [`Operation::CalculateAll`] of the
/// plan, which carry their own. The workbook is the one that [`execute_in_order_in`] leaves with
/// the operations as they are. `Copy`, `Cut` and `Paste` use [`Clipboard::global`], which lives
/// as long as the process: what a plan copies is still there for the next plan, of any workbook.
/// Plans that run at the same time use [`execute_with`] with [`Clipboard::new`].
///
/// # Errors
///
/// [`Error`] when an operation cannot be applied or the calculation fails. An error names the
/// first of the operations that the failing step of the plan stands for.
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
    execute_in(workbook, operations, now, clipboard, &mut Selection::new()).map(|_| ())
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
    let plan = optimize(workbook, operations);
    let mut stats = Stats::default();
    run(
        workbook,
        plan.operations(),
        now,
        clipboard,
        selection,
        &mut stats,
    )
    .map_err(|error| match error {
        Error::Operation(index, cause) => Error::Operation(
            plan.sources()
                .get(index)
                .and_then(|sources| sources.first().copied())
                .unwrap_or(index),
            cause,
        ),
        other => other,
    })?;
    Ok(stats)
}

/// Applies `operations` one after the other, without planning, calculating as [`execute_in`]
/// does. It is the definition of what a plan leaves: [`execute_in`] gives the same workbook, and
/// the tests compare the two.
///
/// # Errors
///
/// The same as [`execute`], naming the operation of `operations` that failed.
pub fn execute_in_order_in(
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

/// What a run did, to compare runs that leave the same workbook.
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

/// Applies `operation` as [`apply_in`] does, with what the formulas read kept in `session`: the
/// operations that leave the formulas as they are use it, and any other drops it. Gives whether a
/// formula became a value, which flags the formulas that read it.
fn apply_with(
    workbook: &mut Workbook,
    operation: &Operation,
    selection: &mut Selection,
    clipboard: &Clipboard,
    session: &mut Session,
) -> Result<bool, Error> {
    match operation {
        Operation::ToValues { sheet, first, last } => {
            selection.invalidate();
            values::to_values_in(workbook, sheet, *first, *last, session)
        }
        Operation::ToValuesRanges { sheet, ranges } => {
            selection.invalidate();
            values::to_values_ranges_in(workbook, sheet, ranges, session)
        }
        Operation::HideRows { sheet, runs } => {
            selection.invalidate();
            rows::hide_rows_in(workbook, sheet, runs, session).map(|()| false)
        }
        Operation::ShowRows { sheet, runs } => {
            selection.invalidate();
            rows::show_rows_in(workbook, sheet, runs, session).map(|()| false)
        }
        // The selection says how many formulas it converts only when it runs, so the formulas that
        // read them are taken to be flagged.
        Operation::ToValuesSelected => {
            apply_in(workbook, operation, selection, clipboard).map(|()| true)
        }
        Operation::HideColumns { .. }
        | Operation::ShowColumns { .. }
        | Operation::Select { .. }
        | Operation::Find { .. }
        | Operation::Calculate { .. }
        | Operation::CalculateAll { .. } => {
            apply_in(workbook, operation, selection, clipboard).map(|()| false)
        }
        _ => {
            session.invalidate();
            apply_in(workbook, operation, selection, clipboard).map(|()| false)
        }
    }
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
    // What the formulas read is kept from one operation to the next while the operations leave the
    // formulas as they are; the first that writes them again makes it be read again.
    let mut session = Session::new();
    let calculate =
        |workbook: &mut Workbook, options: Options, stats: &mut Stats, session: &mut Session| {
            let report = session.recalculate(workbook, options)?;
            stats.calculations += 1;
            stats.calculated += report.calculated;
            stats.circular += report.circular;
            Ok::<(), Error>(())
        };
    for (index, operation) in operations.iter().enumerate() {
        if matches!(
            operation,
            Operation::ToValues { .. }
                | Operation::ToValuesRanges { .. }
                | Operation::ToValuesSelected
                | Operation::Find { .. }
                | Operation::FindReplace { .. }
        ) && !calculated
        {
            calculate(workbook, options, stats, &mut session)?;
            calculated = true;
        }
        let converted = apply_with(workbook, operation, selection, clipboard, &mut session)
            .map_err(|cause| Error::Operation(index, Box::new(cause)))?;
        stats.operations += 1;
        stats.rewrites += usize::from(rewrites(operation));
        // An operation that changes what the formulas read makes the next replacement
        // calculate again, and so does a replacement that converted formulas, which flags the
        // formulas that read the cells it converts. One that converted none changed nothing.
        if dirties(operation) || converted {
            calculated = false;
        }
        if matches!(
            operation,
            Operation::Calculate { .. } | Operation::CalculateAll { .. }
        ) {
            calculated = true;
        }
    }
    calculate(workbook, options, stats, &mut session)
}
