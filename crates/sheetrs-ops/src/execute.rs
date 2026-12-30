//! Running a plan: the planner fuses what can be fused, and the formulas are calculated before
//! they are replaced by their values and after the operations that change what they read.

use sheetrs_calc::{Clock, Options, Session};
use sheetrs_core::Workbook;

use crate::{Clipboard, Error, Operation, Refs, apply_step, find_replace, optimize, targets};

/// Plans `operations` and runs them on `workbook`, calculating what each needs and once at the
/// end. `now` is the moment that `TODAY` and `NOW` give, and `clipboard` the one that `Copy` and
/// `Cut` fill and `Paste` writes out: [`Clipboard::new`] for one of its own, or
/// [`Clipboard::global`] to share it with whatever else in the process asks for it.
///
/// # Errors
///
/// [`Error`] when an operation cannot be applied or the calculation fails. An error names the
/// first of the operations that the failing step of the plan stands for.
pub fn execute(
    workbook: &mut Workbook,
    operations: &[Operation],
    now: Clock,
    clipboard: &Clipboard,
) -> Result<Stats, Error> {
    let plan = optimize(workbook, operations);
    let mut stats = Stats::default();
    run(workbook, plan.operations(), now, clipboard, &mut stats).map_err(|error| match error {
        Error::Operation(index, cause) => Error::Operation(
            plan.sources()
                .get(index)
                .and_then(|sources| sources.first().copied())
                .unwrap_or(index),
            cause,
        ),
        other => other,
    })?;
    // The ignored steps of the plan, as the operations that they stand for.
    let mut unchanged: Vec<usize> = stats
        .unchanged
        .iter()
        .flat_map(|&step| plan.sources().get(step).cloned().unwrap_or_default())
        .collect();
    unchanged.sort_unstable();
    stats.unchanged = unchanged;
    Ok(stats)
}

/// Applies `operations` one after the other, without planning, calculating as [`execute`]
/// does. It is the definition of what a plan leaves: [`execute`] gives the same workbook, and
/// the tests compare the two.
///
/// # Errors
///
/// The same as [`execute`], naming the operation of `operations` that failed.
#[doc(hidden)]
pub fn execute_unplanned(
    workbook: &mut Workbook,
    operations: &[Operation],
    now: Clock,
    clipboard: &Clipboard,
) -> Result<Stats, Error> {
    let mut stats = Stats::default();
    run(workbook, operations, now, clipboard, &mut stats)?;
    Ok(stats)
}

/// What a run did, to compare runs that leave the same workbook.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Stats {
    /// The operations, by their place among those given, that the office ignores without an error
    /// and that therefore changed nothing: a command whose rectangle cuts an array formula, a
    /// paste of an empty clipboard, a rename to a sheet name that is not valid or is taken, hiding
    /// the only sheet shown.
    pub unchanged: Vec<usize>,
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

/// Whether `operation` reads the calculated results of the formulas: a conversion to values, a
/// replacement of texts and any operation whose references come from a `find`.
fn reads_results(operation: &Operation) -> bool {
    match operation {
        Operation::ToValues { .. } | Operation::FindReplace { .. } => true,
        Operation::Delete { target }
        | Operation::Insert { target }
        | Operation::Hide { target }
        | Operation::Show { target }
        | Operation::Clear { target, .. }
        | Operation::Copy { target }
        | Operation::Cut { target }
        | Operation::Paste { target }
        | Operation::PasteSpecial { target, .. } => target.finds(),
        _ => false,
    }
}

/// Whether the references that `target` gives are known without the workbook and are all of the
/// kinds `kinds` says.
fn only(target: &Refs, kinds: &[&str]) -> bool {
    target
        .literal()
        .is_some_and(|all| all.iter().all(|found| kinds.contains(&found.kind())))
}

/// Whether `operation` changes what the formulas read, or marks them stale, so that the next
/// operation that reads their results calculates first. Hiding or showing columns and sheets
/// leaves the formulas as they are; rows are what formulas can depend on.
pub(crate) fn dirties(operation: &Operation) -> bool {
    match operation {
        Operation::Hide { target } | Operation::Show { target } => {
            !only(target, &["columns", "sheet"])
        }
        Operation::Delete { .. }
        | Operation::Insert { .. }
        | Operation::Clear { .. }
        | Operation::FindReplace { .. }
        | Operation::Cut { .. }
        | Operation::Paste { .. }
        | Operation::PasteSpecial { .. }
        | Operation::AddName { .. }
        | Operation::RenameName { .. }
        | Operation::AddSheet { .. }
        | Operation::DuplicateSheet { .. }
        | Operation::MoveSheet { .. } => true,
        _ => false,
    }
}

/// Whether `operation` moves lines and writes the formulas again.
fn rewrites(operation: &Operation) -> bool {
    match operation {
        Operation::Delete { target } => !only(target, &["sheet"]),
        Operation::Insert { .. } => true,
        _ => false,
    }
}

/// Applies `operation` as [`crate::apply`] does, with what the formulas read kept in `session`: the
/// operations that leave the formulas as they are use it, and any other drops it. Gives whether a
/// formula became a value, which flags the formulas that read it, and whether the operation took
/// effect.
fn apply_keeping(
    workbook: &mut Workbook,
    operation: &Operation,
    clipboard: &Clipboard,
    session: &mut Session,
    now: Clock,
) -> Result<(bool, bool), Error> {
    match operation {
        Operation::FindReplace {
            within,
            search,
            replacement,
        } => {
            session.invalidate();
            let within = within.resolve(workbook)?;
            find_replace(workbook, &within, search, replacement, now).map(|_| (false, true))
        }
        Operation::ToValues { target } => {
            targets::to_values(workbook, &target.resolve(workbook)?, session)
                .map(|converted| (converted == Some(true), converted.is_some()))
        }
        Operation::Hide { target } | Operation::Show { target } => {
            let references = target.resolve(workbook)?;
            let what = if matches!(operation, Operation::Hide { .. }) {
                targets::Visibility::Hide
            } else {
                targets::Visibility::Show
            };
            if references.iter().any(|found| found.kind() == "sheet") {
                session.invalidate();
            }
            targets::visibility(workbook, &references, what, session).map(|done| (false, done))
        }
        Operation::Calculate { .. } | Operation::CalculateAll { .. } => {
            apply_step(workbook, operation, now, clipboard).map(|done| (false, done))
        }
        _ => {
            session.invalidate();
            apply_step(workbook, operation, now, clipboard).map(|done| (false, done))
        }
    }
}

/// Runs `operations` as [`execute`] does, with the counts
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
        if reads_results(operation) && !calculated {
            calculate(workbook, options, stats, &mut session)?;
            calculated = true;
        }
        let (converted, took_effect) =
            apply_keeping(workbook, operation, clipboard, &mut session, now)
                .map_err(|cause| Error::Operation(index, Box::new(cause)))?;
        stats.operations += 1;
        if !took_effect {
            stats.unchanged.push(index);
        }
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
