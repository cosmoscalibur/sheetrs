//! The lazy planner: it reorders and fuses the operations of a plan, with a rule only where the
//! workbook it leaves is the one that running the plan in order, one operation after the other,
//! leaves, and keeps the order everywhere else.
//!
//! Running in order is [`crate::execute`]: it is the reference that every rule is checked
//! against, and `docs/specs/ops/planner.md` lists the rules and the tests that cover them.

use std::collections::HashMap;

use sheetrs_calc::{Clock, Dependencies};
use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, Workbook};

use crate::axis::{AxisMap, Run, merged};
use crate::execute::{Stats, dirties, run};
use crate::lines::Axis;
use crate::{
    CellsRef, Clipboard, ColumnsRef, Error, Needle, Operation, Reference, RowsRef, Selection,
};

/// The frame the coordinates of a plan are written in.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Frame {
    /// Each operation names lines as the operations before it left them, as a person does in the
    /// application.
    Sequential,
    /// Every operation names lines of the workbook as it was read, whatever the operations
    /// before it deleted or inserted. Deleting row 3 twice deletes the rows 3 and 4 of the
    /// workbook that was read, which deleting rows 3 and 4 does in this frame too. A line that an
    /// earlier operation deleted is not there to be named again, and lines inserted by the plan
    /// have no coordinate. Operations that name cells in the workbook that are not whole sheets
    /// or names (`Find`, `FindReplace`, `Copy`, `Cut` and `Paste` with a rectangle, rows or
    /// columns as target) have no meaning here and are refused with [`Error::FrameUnsupported`].
    Original,
}

/// What the planner may assume about the results that the formulas of the workbook cache.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Caches {
    /// Nothing: before it moves a conversion to values ahead of a deletion, the planner
    /// calculates a copy of the workbook and checks that neither the incremental calculation nor
    /// the complete one changes it, which holds when no formula is stale and every cached result
    /// is the calculated one. It costs two calculations of the copy.
    Verified,
    /// The caller guarantees that no formula is stale and every cached result is the one the
    /// formula calculates, as in a workbook that `LibreOffice` saved after calculating it. A
    /// deletion marks every formula of its sheet stale, so a conversion that follows it converts a
    /// result that is calculated again, and one that goes before it converts the cached one; the
    /// two are the same only under this guarantee.
    Trusted,
}

/// A plan that gives the workbook the same result as another, and where each of its operations
/// came from.
#[derive(Debug, Clone, PartialEq)]
pub struct Plan {
    operations: Vec<Operation>,
    sources: Vec<Vec<usize>>,
}

impl Plan {
    /// The operations to run, in order, with coordinates in the sequential frame.
    #[must_use]
    pub fn operations(&self) -> &[Operation] {
        &self.operations
    }

    /// For each operation of the plan, the places in the list the planner was given of the
    /// operations that it stands for: one for most, several for the ones that fuse others.
    #[must_use]
    pub fn sources(&self) -> &[Vec<usize>] {
        &self.sources
    }
}

#[derive(Debug, Clone)]
struct Item {
    op: Operation,
    sources: Vec<usize>,
}

/// The sheet and the runs of lines that an operation deletes, in the lines before it.
fn deleted(op: &Operation) -> Option<(&str, Axis, Vec<Run>)> {
    match op {
        Operation::DeleteRows {
            sheet,
            first,
            count,
        } => Some((
            sheet,
            Axis::Rows,
            vec![(u64::from(*first), u64::from(*count))],
        )),
        Operation::DeleteColumns {
            sheet,
            first,
            count,
        } => Some((
            sheet,
            Axis::Columns,
            vec![(u64::from(*first), u64::from(*count))],
        )),
        Operation::DeleteRowRuns { sheet, runs } => Some((sheet, Axis::Rows, widen(runs))),
        Operation::DeleteColumnRuns { sheet, runs } => Some((sheet, Axis::Columns, widen(runs))),
        _ => None,
    }
}

fn widen(runs: &[(u32, u32)]) -> Vec<Run> {
    runs.iter()
        .map(|(first, count)| (u64::from(*first), u64::from(*count)))
        .collect()
}

fn narrow(runs: &[Run]) -> Vec<(u32, u32)> {
    runs.iter()
        .filter_map(|(first, count)| {
            Some((u32::try_from(*first).ok()?, u32::try_from(*count).ok()?))
        })
        .collect()
}

/// The deletion of `runs`, as the simplest operation that does it.
fn delete_op(sheet: &str, axis: Axis, runs: &[Run]) -> Option<Operation> {
    let sheet = sheet.to_owned();
    let narrowed = narrow(runs);
    if narrowed.len() != runs.len() {
        return None;
    }
    Some(match (axis, narrowed.as_slice()) {
        (Axis::Rows, [(first, count)]) => Operation::DeleteRows {
            sheet,
            first: *first,
            count: *count,
        },
        (Axis::Columns, [(first, count)]) => Operation::DeleteColumns {
            sheet,
            first: *first,
            count: *count,
        },
        (Axis::Rows, _) => Operation::DeleteRowRuns {
            sheet,
            runs: narrowed,
        },
        (Axis::Columns, _) => Operation::DeleteColumnRuns {
            sheet,
            runs: narrowed,
        },
    })
}

/// The sheet and axis of an insertion.
fn inserted(op: &Operation) -> Option<(&str, Axis)> {
    match op {
        Operation::AddRows { sheet, .. } => Some((sheet, Axis::Rows)),
        Operation::AddColumns { sheet, .. } => Some((sheet, Axis::Columns)),
        _ => None,
    }
}

/// An operation that hides or shows lines.
struct Hiding<'a> {
    sheet: &'a str,
    axis: Axis,
    /// Whether the lines are hidden, and not shown.
    hide: bool,
    runs: &'a [(u32, u32)],
}

fn visibility(op: &Operation) -> Option<Hiding<'_>> {
    let (sheet, axis, hide, runs) = match op {
        Operation::HideRows { sheet, runs } => (sheet, Axis::Rows, true, runs),
        Operation::ShowRows { sheet, runs } => (sheet, Axis::Rows, false, runs),
        Operation::HideColumns { sheet, runs } => (sheet, Axis::Columns, true, runs),
        Operation::ShowColumns { sheet, runs } => (sheet, Axis::Columns, false, runs),
        _ => return None,
    };
    Some(Hiding {
        sheet,
        axis,
        hide,
        runs,
    })
}

fn visibility_op(sheet: &str, axis: Axis, hide: bool, runs: &[Run]) -> Operation {
    let (sheet, runs) = (sheet.to_owned(), narrow(runs));
    match (axis, hide) {
        (Axis::Rows, true) => Operation::HideRows { sheet, runs },
        (Axis::Rows, false) => Operation::ShowRows { sheet, runs },
        (Axis::Columns, true) => Operation::HideColumns { sheet, runs },
        (Axis::Columns, false) => Operation::ShowColumns { sheet, runs },
    }
}

fn limit(axis: Axis) -> u64 {
    u64::from(match axis {
        Axis::Rows => MAX_ROWS,
        Axis::Columns => MAX_COLS,
    })
}

/// The sheets that `references` name; `None` when one is a defined name, whose sheet is not
/// known without the workbook.
fn sheets_of(references: &[Reference]) -> Option<Vec<&str>> {
    references
        .iter()
        .map(|reference| match reference {
            Reference::Sheet(found) => Some(found.sheet.as_str()),
            Reference::Columns(found) => Some(found.sheet.as_str()),
            Reference::Rows(found) => Some(found.sheet.as_str()),
            Reference::Cells(found) => Some(found.sheet.as_str()),
            Reference::Name(_) => None,
        })
        .collect()
}

/// What an operation does, as far as the rules tell.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Class<'a> {
    /// Deletes or inserts lines of a sheet.
    Lines(&'a str, Axis),
    /// Hides or shows lines of a sheet.
    Hide(&'a str, Axis),
    /// Adds to the selection, with no reading of the workbook, and what sheets it names.
    Select(Vec<&'a str>),
    /// Adds to the selection what a text that is fixed finds, and the sheets it looks in.
    Find(Vec<&'a str>),
    /// Empties the cells of a sheet.
    Clear(&'a str),
    /// Calculates.
    Calc,
    /// None of the others: no rule moves anything past it.
    Other,
}

/// Whether two operations of these classes leave the same workbook in either order.
fn commute(a: &Class<'_>, b: &Class<'_>) -> bool {
    use Class::{Calc, Clear, Find, Hide, Lines, Select};
    match (a, b) {
        (Lines(x, _), Lines(y, _) | Clear(y)) | (Clear(y), Lines(x, _)) => x != y,
        (Lines(x, left), Hide(y, right)) | (Hide(y, right), Lines(x, left)) => {
            x != y || left != right
        }
        (Hide(x, left), Hide(y, right)) => x != y || left != right,
        (Lines(x, _), Select(sheets) | Find(sheets))
        | (Select(sheets) | Find(sheets), Lines(x, _)) => !sheets.contains(x),
        (Hide(_, Axis::Columns), Select(_) | Find(_) | Clear(_) | Calc)
        | (Select(_) | Find(_) | Clear(_) | Calc, Hide(_, Axis::Columns))
        | (Hide(_, Axis::Rows), Select(_) | Find(_))
        | (Select(_) | Find(_), Hide(_, Axis::Rows)) => true,
        _ => false,
    }
}

/// What the cells that a `ToValues` converts depend on, in the coordinates of the workbook as it
/// was read.
struct Cone {
    areas: Vec<sheetrs_formula::Resolved>,
    opaque: bool,
    reads_hidden: bool,
}

struct Planner<'a> {
    workbook: &'a Workbook,
    dependencies: Option<Dependencies>,
    out: Vec<Item>,
    /// The names of the sheets, as the plan so far leaves them.
    names: Vec<String>,
    /// Set when the names of the sheets cannot be known, which stops every rule.
    poisoned: bool,
    /// Whether the workbook is still the one that was read, but for what the rules keep track of:
    /// nothing has pasted formulas into it.
    unchanged_shape: bool,
    caches: Caches,
    /// Whether the caches of the workbook are fresh, once known.
    fresh: Option<bool>,
}

impl<'a> Planner<'a> {
    fn new(workbook: &'a Workbook, caches: Caches) -> Self {
        Self {
            caches,
            fresh: None,
            workbook,
            dependencies: None,
            out: Vec::new(),
            names: workbook
                .sheets()
                .map(|view| view.name().to_owned())
                .collect(),
            poisoned: false,
            unchanged_shape: true,
        }
    }

    fn known(&self, sheet: &str) -> bool {
        !self.poisoned && self.names.iter().any(|name| name == sheet)
    }

    /// A sheet whose deletions can be fused: it exists and has no array formula that a deletion
    /// could cut in one order and not in the other.
    fn fusable(&self, sheet: &str) -> bool {
        self.unchanged_shape
            && self.known(sheet)
            && self
                .workbook
                .sheet(sheet)
                .is_none_or(|view| view.array_areas().is_empty())
    }

    fn class<'b>(&self, op: &'b Operation) -> Class<'b> {
        if self.poisoned {
            return Class::Other;
        }
        if let Some((sheet, axis, _)) = deleted(op)
            && self.known(sheet)
        {
            return Class::Lines(sheet, axis);
        }
        if let Some((sheet, axis)) = inserted(op)
            && self.known(sheet)
        {
            return Class::Lines(sheet, axis);
        }
        if let Some(hiding) = visibility(op)
            && self.known(hiding.sheet)
        {
            return Class::Hide(hiding.sheet, hiding.axis);
        }
        match op {
            Operation::Select { references } => sheets_of(references)
                .filter(|sheets| sheets.iter().all(|sheet| self.known(sheet)))
                .map_or(Class::Other, Class::Select),
            Operation::Find {
                target,
                search,
                scope,
            } if search.needle == Needle::Constant => {
                let sheets = sheets_of(std::slice::from_ref(target))
                    .zip(scope.as_deref().map_or_else(|| Some(Vec::new()), sheets_of));
                sheets
                    .map(|(mut all, more)| {
                        all.extend(more);
                        all
                    })
                    .filter(|all| all.iter().all(|sheet| self.known(sheet)))
                    .map_or(Class::Other, Class::Find)
            }
            Operation::Clear { target } => match target {
                Reference::Name(_) => Class::Other,
                other => sheets_of(std::slice::from_ref(other))
                    .and_then(|sheets| sheets.first().copied())
                    .filter(|sheet| self.known(sheet))
                    .map_or(Class::Other, Class::Clear),
            },
            Operation::Calculate { .. } | Operation::CalculateAll { .. } => Class::Calc,
            _ => Class::Other,
        }
    }

    /// Whether the operation leaves the formulas of the workbook reading what they read, or less:
    /// what it does not do is write a formula, a name or a sheet.
    fn keeps_reads(op: &Operation) -> bool {
        matches!(
            op,
            Operation::DeleteRows { .. }
                | Operation::DeleteColumns { .. }
                | Operation::DeleteRowRuns { .. }
                | Operation::DeleteColumnRuns { .. }
                | Operation::HideRows { .. }
                | Operation::ShowRows { .. }
                | Operation::HideColumns { .. }
                | Operation::ShowColumns { .. }
                | Operation::Select { .. }
                | Operation::Find { .. }
                | Operation::Calculate { .. }
                | Operation::CalculateAll { .. }
                | Operation::ToValues { .. }
                | Operation::Clear { .. }
                | Operation::ClearSelected
                | Operation::ToValuesSelected
                | Operation::Copy { .. }
        )
    }

    /// The places before the first operation of the output that writes a formula, a name or a
    /// sheet.
    fn pure_prefix(&self) -> usize {
        self.out
            .iter()
            .position(|item| !Self::keeps_reads(&item.op))
            .unwrap_or(self.out.len())
    }

    /// What the operation `a` and a later `b` become when they are fused; `None` when they are
    /// not.
    fn fuse(&self, a: &Operation, b: &Operation) -> Option<Vec<Operation>> {
        if let (Some(first), Some(second)) = (deleted(a), deleted(b))
            && first.0 == second.0
            && first.1 == second.1
            && self.fusable(first.0)
            && first.2.iter().chain(&second.2).all(|(_, count)| *count > 0)
        {
            return Self::fuse_deletions(first.0, first.1, &first.2, &second.2);
        }
        if let (Some(first), Some(second)) = (visibility(a), visibility(b))
            && first.sheet == second.sheet
            && first.axis == second.axis
            && self.known(first.sheet)
        {
            return Self::fuse_visibility(&first, &second);
        }
        match (a, b) {
            (
                Operation::ToValues {
                    sheet: left,
                    first: a_first,
                    last: a_last,
                },
                Operation::ToValues {
                    sheet: right,
                    first: b_first,
                    last: b_last,
                },
            ) if left == right => {
                let run = |x: u32, y: u32| (u64::from(x.min(y)), u64::from(x.abs_diff(y)) + 1);
                let ((row, rows), (col, cols)) = join_rectangles(
                    (run(a_first.row, a_last.row), run(a_first.col, a_last.col)),
                    (run(b_first.row, b_last.row), run(b_first.col, b_last.col)),
                )?;
                Some(vec![Operation::ToValues {
                    sheet: left.clone(),
                    first: CellPos {
                        row: u32::try_from(row).ok()?,
                        col: u32::try_from(col).ok()?,
                    },
                    last: CellPos {
                        row: u32::try_from(row + rows - 1).ok()?,
                        col: u32::try_from(col + cols - 1).ok()?,
                    },
                }])
            }
            (Operation::Select { references: left }, Operation::Select { references: right }) => {
                let mut all = left.clone();
                all.extend(right.iter().cloned());
                Some(vec![Operation::Select { references: all }])
            }
            (
                Operation::Calculate { .. },
                Operation::Calculate { .. } | Operation::CalculateAll { .. },
            )
            | (Operation::CalculateAll { .. }, Operation::CalculateAll { .. }) => {
                Some(vec![b.clone()])
            }
            _ => None,
        }
    }

    /// The one deletion that two deletions of the lines of a sheet make: the lines they delete, in
    /// the workbook as it was read, joined.
    fn fuse_deletions(
        sheet: &str,
        axis: Axis,
        first: &[Run],
        second: &[Run],
    ) -> Option<Vec<Operation>> {
        let mut map = AxisMap::new();
        let mut removed = Vec::new();
        for run in first.iter().rev().chain(second.iter().rev()) {
            removed.extend(map.delete(*run));
        }
        let runs = merged(removed);
        if runs
            .iter()
            .any(|(first, count)| first + count > limit(axis))
        {
            return None;
        }
        Some(vec![delete_op(sheet, axis, &runs)?])
    }

    /// The operations that hiding or showing lines, and then hiding or showing lines again, make:
    /// the last state of each line.
    fn fuse_visibility(first: &Hiding<'_>, second: &Hiding<'_>) -> Option<Vec<Operation>> {
        let (sheet, axis) = (first.sheet, first.axis);
        let (before, after) = (merged(widen(first.runs)), merged(widen(second.runs)));
        if before
            .iter()
            .chain(&after)
            .any(|(start, count)| start + count > limit(axis))
        {
            return None;
        }
        let before: Vec<Run> = before.into_iter().filter(|(_, count)| *count > 0).collect();
        let after: Vec<Run> = after.into_iter().filter(|(_, count)| *count > 0).collect();
        if first.hide == second.hide {
            let all = merged(before.into_iter().chain(after).collect());
            return Some(vec![visibility_op(sheet, axis, first.hide, &all)]);
        }
        // The first leaves some lines as the second does not, so they keep the state of the
        // first; the second sets its own.
        let kept = subtract(&before, &after);
        let mut result = Vec::new();
        if second.hide {
            if !kept.is_empty() {
                result.push(visibility_op(sheet, axis, false, &kept));
            }
            result.push(visibility_op(sheet, axis, true, &after));
        } else {
            result.push(visibility_op(sheet, axis, false, &after));
            if !kept.is_empty() {
                result.push(visibility_op(sheet, axis, true, &kept));
            }
        }
        Some(result)
    }

    /// Puts `item` in the output: joined to an earlier operation when they fuse and everything
    /// between them commutes with it, and after the last one it cannot pass otherwise.
    fn place(&mut self, item: Item) {
        let mut at = self.out.len();
        while at > 0 {
            let before = &self.out[at - 1];
            if let Some(fused) = self.fuse(&before.op, &item.op) {
                let mut sources = before.sources.clone();
                sources.extend(item.sources.iter().copied());
                let items = fused.into_iter().map(|op| Item {
                    op,
                    sources: sources.clone(),
                });
                self.out.splice(at - 1..at, items);
                return;
            }
            if commute(&self.class(&before.op), &self.class(&item.op)) {
                at -= 1;
            } else {
                break;
            }
        }
        self.note(&item.op);
        self.out.push(item);
    }

    /// What the plan so far says about the sheets of the workbook, after `op`.
    fn note(&mut self, op: &Operation) {
        match op {
            Operation::AddSheet { name, .. } => self.names.push(name.clone()),
            Operation::RenameSheet { sheet, name } => {
                match self.names.iter_mut().find(|found| *found == sheet) {
                    Some(found) => name.clone_into(found),
                    None => self.poisoned = true,
                }
            }
            Operation::DeleteSheet { sheet } => {
                let lowered = sheet.to_lowercase();
                self.names.retain(|name| name.to_lowercase() != lowered);
            }
            Operation::DuplicateSheet { .. } => self.poisoned = true,
            Operation::Paste { .. } | Operation::PasteSpecial { .. } => {
                self.unchanged_shape = false;
            }
            _ => {}
        }
    }

    /// Whether the results the formulas cache are the ones that calculating them gives.
    fn caches_are_fresh(&mut self) -> bool {
        if self.caches == Caches::Trusted {
            return true;
        }
        let workbook = self.workbook;
        *self.fresh.get_or_insert_with(|| {
            let now = Clock::Fixed(45_000.0);
            let mut copy = workbook.clone();
            let calculated = |copy: &mut Workbook, all| {
                sheetrs_calc::recalculate(copy, sheetrs_calc::Options { now, all }).is_ok()
            };
            let before = workbook.fingerprint();
            calculated(&mut copy, false) && copy.fingerprint() == before && {
                calculated(&mut copy, true) && copy.fingerprint() == before
            }
        })
    }

    fn sheet_index(&self, sheet: &str) -> Option<usize> {
        self.workbook.sheets().position(|view| view.name() == sheet)
    }

    /// The lines of the workbook as it was read that the output up to `upto` leaves at each place,
    /// for the sheets and axes it deletes from.
    fn replay(&self, upto: usize) -> HashMap<(String, Axis), AxisMap> {
        let mut maps: HashMap<(String, Axis), AxisMap> = HashMap::new();
        for item in &self.out[..upto] {
            if let Some((sheet, axis, runs)) = deleted(&item.op) {
                let map = maps
                    .entry((sheet.to_owned(), axis))
                    .or_insert_with(AxisMap::new);
                for run in runs.iter().rev() {
                    map.delete(*run);
                }
            }
        }
        maps
    }

    /// Moves each conversion to values that ends the plan to before the deletions that come first,
    /// when every rule allows it, so that the formulas it converts are not written again.
    ///
    /// Running in order, the formulas that the deletions leave stale are calculated in one pass
    /// before the first conversion that follows them. The conversion moves only where it leaves
    /// that pass as it is: with nothing that makes formulas stale before it or after it but the
    /// deletions it passes, the one pass that the plan runs at its end calculates what that pass
    /// did.
    fn lift_conversions(&mut self) {
        if self.poisoned || !self.unchanged_shape {
            return;
        }
        let first = self.out.iter().position(|item| dirties(&item.op));
        let last = self.out.iter().rposition(|item| dirties(&item.op));
        let (Some(first), Some(last)) = (first, last) else {
            return;
        };
        let mut at = last + 1;
        while at < self.out.len() {
            if matches!(self.out[at].op, Operation::ToValues { .. })
                && let Some(moved) = self.lifted(at, first, &mut None)
            {
                let item = self.out.remove(at);
                self.out.insert(
                    first,
                    Item {
                        op: moved,
                        sources: item.sources,
                    },
                );
            }
            at += 1;
        }
    }

    /// The conversion at the place `at` of the output as it is at the place `target`, when every
    /// operation between them lets it pass.
    fn lifted(&mut self, at: usize, target: usize, cone: &mut Option<Cone>) -> Option<Operation> {
        let Operation::ToValues { sheet, first, last } = self.out[at].op.clone() else {
            return None;
        };
        let mut rows: Run = (
            u64::from(first.row.min(last.row)),
            u64::from(first.row.abs_diff(last.row)) + 1,
        );
        let mut columns: Run = (
            u64::from(first.col.min(last.col)),
            u64::from(first.col.abs_diff(last.col)) + 1,
        );
        for before in (target + 1..=at).rev() {
            let crossed = self.out[before - 1].op.clone();
            let passes = match self.class(&crossed) {
                Class::Select(_) | Class::Hide(_, Axis::Columns) => true,
                Class::Hide(_, Axis::Rows) => {
                    self.pure_prefix() >= before
                        && !self
                            .cone_of(cone, &sheet, rows, columns, before)
                            .reads_hidden
                }
                Class::Lines(over, axis) => deleted(&crossed).is_some_and(|(_, _, runs)| {
                    self.lift_over(
                        cone,
                        &sheet,
                        &mut rows,
                        &mut columns,
                        (over, axis, &runs),
                        before,
                    )
                }),
                _ => matches!(crossed, Operation::ToValues { .. }),
            };
            if !passes {
                return None;
            }
        }
        let from = |run: Run| u32::try_from(run.0).ok();
        let end = |run: Run| u32::try_from(run.0 + run.1 - 1).ok();
        Some(Operation::ToValues {
            sheet,
            first: CellPos {
                row: from(rows)?,
                col: from(columns)?,
            },
            last: CellPos {
                row: end(rows)?,
                col: end(columns)?,
            },
        })
    }

    /// What the formulas of the rectangle depend on, in the coordinates of the workbook as it was
    /// read, found once. It is opaque when the rectangle holds a line that the plan inserted.
    fn cone_of<'c>(
        &mut self,
        cache: &'c mut Option<Cone>,
        sheet: &str,
        rows: Run,
        columns: Run,
        at: usize,
    ) -> &'c Cone {
        let found = match cache.take() {
            Some(found) => found,
            None => self.compute_cone(sheet, rows, columns, at).unwrap_or(Cone {
                areas: Vec::new(),
                opaque: true,
                reads_hidden: true,
            }),
        };
        cache.insert(found)
    }

    fn compute_cone(&mut self, sheet: &str, rows: Run, columns: Run, at: usize) -> Option<Cone> {
        let index = self.sheet_index(sheet)?;
        let maps = self.replay(at);
        let fresh = AxisMap::new();
        let row_runs = maps
            .get(&(sheet.to_owned(), Axis::Rows))
            .unwrap_or(&fresh)
            .originals(rows)?;
        let column_runs = maps
            .get(&(sheet.to_owned(), Axis::Columns))
            .unwrap_or(&fresh)
            .originals(columns)?;
        let workbook = self.workbook;
        let dependencies = self
            .dependencies
            .get_or_insert_with(|| Dependencies::of(workbook));
        let mut found = Cone {
            areas: Vec::new(),
            opaque: false,
            reads_hidden: false,
        };
        for (row, row_count) in &row_runs {
            for (column, column_count) in &column_runs {
                let cone = dependencies.cone(
                    workbook,
                    index,
                    CellPos {
                        row: u32::try_from(*row).ok()?,
                        col: u32::try_from(*column).ok()?,
                    },
                    CellPos {
                        row: u32::try_from(row + row_count - 1).ok()?,
                        col: u32::try_from(column + column_count - 1).ok()?,
                    },
                );
                found.opaque |= cone.opaque;
                found.reads_hidden |= cone.reads_hidden;
                found.areas.extend(cone.areas);
            }
        }
        Some(found)
    }

    /// Whether the conversion can go before the deletion `over` at the place `at - 1` of the
    /// output, and, when it can, gives it the rectangle in the lines before the deletion.
    fn lift_over(
        &mut self,
        cone: &mut Option<Cone>,
        sheet: &str,
        rows: &mut Run,
        columns: &mut Run,
        (over, axis, runs): (&str, Axis, &[Run]),
        at: usize,
    ) -> bool {
        if !self.unchanged_shape || self.pure_prefix() < at || !self.caches_are_fresh() {
            return false;
        }
        let Some(target) = self.sheet_index(over) else {
            return false;
        };
        // The lines the deletion removes, in the workbook as it was read.
        let before = self.replay(at - 1);
        let fresh = AxisMap::new();
        let map = before.get(&(over.to_owned(), axis)).unwrap_or(&fresh);
        let mut gone: Vec<Run> = Vec::new();
        for run in runs {
            match map.originals(*run) {
                Some(found) => gone.extend(found),
                None => return false,
            }
        }
        let found = self.cone_of(cone, sheet, *rows, *columns, at);
        if found.opaque {
            return false;
        }
        let touched = found.areas.iter().any(|area| {
            let (low, high) = match axis {
                Axis::Rows => area.rows,
                Axis::Columns => area.columns,
            };
            area.sheets.0 <= target
                && target <= area.sheets.1
                && gone.iter().any(|(first, count)| {
                    u64::from(low) < first + count && *first <= u64::from(high)
                })
        });
        if touched {
            return false;
        }
        if sheet == over {
            let place = match axis {
                Axis::Rows => rows,
                Axis::Columns => columns,
            };
            let (first, count) = *place;
            let mut low = first;
            let mut high = first + count - 1;
            for (start, length) in runs {
                if low >= *start {
                    low += length;
                }
                if high >= *start {
                    high += length;
                }
            }
            // A deletion in the middle of the rectangle would split it.
            if high - low + 1 != count {
                return false;
            }
            *place = (low, count);
        }
        true
    }
}

/// The runs of `left` that `right` does not cover.
fn subtract(left: &[Run], right: &[Run]) -> Vec<Run> {
    let mut rest: Vec<Run> = Vec::new();
    for (first, count) in left {
        let mut start = *first;
        let end = first + count;
        for (low, length) in right {
            let high = low + length;
            if high <= start || *low >= end {
                continue;
            }
            if *low > start {
                rest.push((start, low - start));
            }
            start = start.max(high);
        }
        if start < end {
            rest.push((start, end - start));
        }
    }
    merged(rest)
}

/// The rectangle that two rectangles make together, when they make one: one covers the other, or
/// they have the same rows or the same columns and the others overlap or touch.
fn join_rectangles(
    (rows, columns): (Run, Run),
    (other_rows, other_columns): (Run, Run),
) -> Option<(Run, Run)> {
    let span = |a: Run, b: Run| -> Option<Run> {
        (a.0 <= b.0 + b.1 && b.0 <= a.0 + a.1).then(|| {
            let first = a.0.min(b.0);
            (first, (a.0 + a.1).max(b.0 + b.1) - first)
        })
    };
    let covers =
        |outer: Run, inner: Run| outer.0 <= inner.0 && inner.0 + inner.1 <= outer.0 + outer.1;
    if covers(rows, other_rows) && covers(columns, other_columns) {
        return Some((rows, columns));
    }
    if covers(other_rows, rows) && covers(other_columns, columns) {
        return Some((other_rows, other_columns));
    }
    if rows == other_rows {
        return Some((rows, span(columns, other_columns)?));
    }
    if columns == other_columns {
        return Some((span(rows, other_rows)?, columns));
    }
    None
}

/// The operations in the sequential frame that `operations` stand for in the original frame.
struct Normalizer {
    maps: HashMap<(String, Axis), AxisMap>,
}

impl Normalizer {
    fn map(&mut self, sheet: &str, axis: Axis) -> &mut AxisMap {
        self.maps
            .entry((sheet.to_owned(), axis))
            .or_insert_with(AxisMap::new)
    }

    /// The places the lines `runs` hold now, joined and in order.
    fn currents(&mut self, sheet: &str, axis: Axis, runs: &[Run]) -> Vec<Run> {
        let map = self.map(sheet, axis);
        let mut found: Vec<Run> = runs.iter().flat_map(|run| map.currents(*run)).collect();
        found = merged(found);
        found
    }

    fn rectangles(&mut self, sheet: &str, first: CellPos, last: CellPos) -> Vec<(Run, Run)> {
        let rows = self.currents(
            sheet,
            Axis::Rows,
            &[(
                u64::from(first.row.min(last.row)),
                u64::from(first.row.abs_diff(last.row)) + 1,
            )],
        );
        let columns = self.currents(
            sheet,
            Axis::Columns,
            &[(
                u64::from(first.col.min(last.col)),
                u64::from(first.col.abs_diff(last.col)) + 1,
            )],
        );
        rows.iter()
            .flat_map(|row| columns.iter().map(move |column| (*row, *column)))
            .collect()
    }

    fn reference(&mut self, reference: &Reference) -> Vec<Reference> {
        let cut = |value: u64| u32::try_from(value).unwrap_or(u32::MAX);
        match reference {
            Reference::Sheet(_) | Reference::Name(_) => vec![reference.clone()],
            Reference::Rows(found) => self
                .currents(
                    &found.sheet,
                    Axis::Rows,
                    &[(u64::from(found.first), u64::from(found.count))],
                )
                .into_iter()
                .map(|(first, count)| {
                    Reference::Rows(RowsRef {
                        sheet: found.sheet.clone(),
                        first: cut(first),
                        count: cut(count),
                    })
                })
                .collect(),
            Reference::Columns(found) => self
                .currents(
                    &found.sheet,
                    Axis::Columns,
                    &[(u64::from(found.first), u64::from(found.count))],
                )
                .into_iter()
                .map(|(first, count)| {
                    Reference::Columns(ColumnsRef {
                        sheet: found.sheet.clone(),
                        first: cut(first),
                        count: cut(count),
                    })
                })
                .collect(),
            Reference::Cells(found) => self
                .rectangles(&found.sheet, found.first, found.last)
                .into_iter()
                .map(|((row, rows), (column, columns))| {
                    Reference::Cells(CellsRef {
                        sheet: found.sheet.clone(),
                        first: CellPos {
                            row: cut(row),
                            col: cut(column),
                        },
                        last: CellPos {
                            row: cut(row + rows - 1),
                            col: cut(column + columns - 1),
                        },
                    })
                })
                .collect(),
        }
    }

    fn lines(&mut self, sheet: &str, axis: Axis, runs: &[(u32, u32)]) -> Vec<(u32, u32)> {
        let current = self.currents(sheet, axis, &widen(runs));
        narrow(&current)
    }

    fn translate(&mut self, index: usize, op: &Operation) -> Result<Vec<Operation>, Error> {
        match op {
            Operation::DeleteRows { .. }
            | Operation::DeleteColumns { .. }
            | Operation::DeleteRowRuns { .. }
            | Operation::DeleteColumnRuns { .. }
            | Operation::AddRows { .. }
            | Operation::AddColumns { .. }
            | Operation::HideRows { .. }
            | Operation::ShowRows { .. }
            | Operation::HideColumns { .. }
            | Operation::ShowColumns { .. } => self.translate_lines(index, op),
            Operation::ToValues { .. } | Operation::Clear { .. } | Operation::Select { .. } => {
                Ok(self.translate_cells(op))
            }
            Operation::Find { .. }
            | Operation::FindReplace { .. }
            | Operation::Copy { .. }
            | Operation::Cut { .. }
            | Operation::Paste { .. }
            | Operation::PasteSpecial { .. } => self.translate_search(index, op),
            Operation::RenameSheet { sheet, name } => {
                let keys: Vec<(String, Axis)> = self
                    .maps
                    .keys()
                    .filter(|(found, _)| found == sheet)
                    .cloned()
                    .collect();
                for key in keys {
                    if let Some(map) = self.maps.remove(&key) {
                        self.maps.insert((name.clone(), key.1), map);
                    }
                }
                Ok(vec![op.clone()])
            }
            Operation::DeleteSheet { sheet } => {
                self.maps.retain(|(found, _), _| found != sheet);
                Ok(vec![op.clone()])
            }
            Operation::DuplicateSheet { .. } => Err(Error::FrameUnsupported(index)),
            other => Ok(vec![other.clone()]),
        }
    }

    /// Deletions, insertions, hiding and showing of lines.
    fn translate_lines(&mut self, index: usize, op: &Operation) -> Result<Vec<Operation>, Error> {
        if let Some((sheet, axis, runs)) = deleted(op) {
            let current = self.currents(sheet, axis, &runs);
            for run in current.iter().rev() {
                self.map(sheet, axis).delete(*run);
            }
            return Ok(if current.is_empty() {
                Vec::new()
            } else {
                delete_op(sheet, axis, &current).into_iter().collect()
            });
        }
        if let Some((sheet, axis)) = inserted(op) {
            let (Operation::AddRows { first, count, .. }
            | Operation::AddColumns { first, count, .. }) = op
            else {
                return Err(Error::FrameUnsupported(index));
            };
            let map = self.map(sheet, axis);
            let at = map.insertion_point(u64::from(*first));
            map.insert(at, u64::from(*count));
            let at = u32::try_from(at).map_err(|_| Error::FrameUnsupported(index))?;
            return Ok(vec![match axis {
                Axis::Rows => Operation::AddRows {
                    sheet: sheet.to_owned(),
                    first: at,
                    count: *count,
                },
                Axis::Columns => Operation::AddColumns {
                    sheet: sheet.to_owned(),
                    first: at,
                    count: *count,
                },
            }]);
        }
        let Some(hiding) = visibility(op) else {
            return Err(Error::FrameUnsupported(index));
        };
        let current = self.lines(hiding.sheet, hiding.axis, hiding.runs);
        Ok(if current.is_empty() {
            Vec::new()
        } else {
            vec![visibility_op(
                hiding.sheet,
                hiding.axis,
                hiding.hide,
                &widen(&current),
            )]
        })
    }

    /// Conversions to values, `Clear` and `Select`, which name cells.
    fn translate_cells(&mut self, op: &Operation) -> Vec<Operation> {
        match op {
            Operation::ToValues { sheet, first, last } => self
                .rectangles(sheet, *first, *last)
                .into_iter()
                .map(|((row, rows), (column, columns))| Operation::ToValues {
                    sheet: sheet.clone(),
                    first: CellPos {
                        row: u32::try_from(row).unwrap_or(0),
                        col: u32::try_from(column).unwrap_or(0),
                    },
                    last: CellPos {
                        row: u32::try_from(row + rows - 1).unwrap_or(0),
                        col: u32::try_from(column + columns - 1).unwrap_or(0),
                    },
                })
                .collect(),
            Operation::Clear { target } => self
                .reference(target)
                .into_iter()
                .map(|target| Operation::Clear { target })
                .collect(),
            Operation::Select { references } => {
                let references: Vec<Reference> = references
                    .iter()
                    .flat_map(|reference| self.reference(reference))
                    .collect();
                vec![Operation::Select { references }]
            }
            other => vec![other.clone()],
        }
    }

    /// Searches and the clipboard, which can only name a sheet or a defined name as target.
    fn translate_search(&mut self, index: usize, op: &Operation) -> Result<Vec<Operation>, Error> {
        let (Operation::Find { target, .. }
        | Operation::FindReplace { target, .. }
        | Operation::Copy { target }
        | Operation::Cut { target }
        | Operation::Paste { target }
        | Operation::PasteSpecial { target, .. }) = op
        else {
            return Err(Error::FrameUnsupported(index));
        };
        if !matches!(target, Reference::Sheet(_) | Reference::Name(_)) {
            return Err(Error::FrameUnsupported(index));
        }
        let mut scoped = |scope: &Option<Vec<Reference>>| {
            scope.as_ref().map(|references| {
                references
                    .iter()
                    .flat_map(|reference| self.reference(reference))
                    .collect::<Vec<Reference>>()
            })
        };
        Ok(vec![match op {
            Operation::Find {
                target,
                search,
                scope,
            } => Operation::Find {
                target: target.clone(),
                search: search.clone(),
                scope: scoped(scope),
            },
            Operation::FindReplace {
                target,
                search,
                replacement,
                scope,
                mode,
            } => Operation::FindReplace {
                target: target.clone(),
                search: search.clone(),
                replacement: replacement.clone(),
                scope: scoped(scope),
                mode: *mode,
            },
            other => other.clone(),
        }])
    }
}

/// The plan that gives `workbook` the result that running `operations` in order does.
///
/// `frame` says how the lines in `operations` are numbered, and `caches` what is assumed of the
/// results the formulas cache. The result has coordinates in the sequential frame.
///
/// # Errors
///
/// [`Error::FrameUnsupported`] when an operation cannot be written in the original frame.
pub fn optimize(
    workbook: &Workbook,
    operations: &[Operation],
    frame: Frame,
    caches: Caches,
) -> Result<Plan, Error> {
    let mut sequential: Vec<(Operation, usize)> = Vec::new();
    match frame {
        Frame::Sequential => {
            sequential.extend(operations.iter().cloned().zip(0..));
        }
        Frame::Original => {
            let mut normalizer = Normalizer {
                maps: HashMap::new(),
            };
            for (index, operation) in operations.iter().enumerate() {
                for translated in normalizer.translate(index, operation)? {
                    sequential.push((translated, index));
                }
            }
        }
    }
    let mut planner = Planner::new(workbook, caches);
    for (op, source) in sequential {
        planner.place(Item {
            op,
            sources: vec![source],
        });
    }
    planner.lift_conversions();
    // The run ends with a calculation of the formulas that are due, so one that closes the plan
    // adds nothing.
    while planner
        .out
        .last()
        .is_some_and(|item| matches!(item.op, Operation::Calculate { .. }))
    {
        planner.out.pop();
    }
    let (operations, sources) = planner
        .out
        .into_iter()
        .map(|item| (item.op, item.sources))
        .unzip();
    Ok(Plan {
        operations,
        sources,
    })
}

/// Plans `operations` with [`optimize`] and runs the plan as [`crate::execute`] does, calculating
/// where it needs to. It leaves the workbook that [`crate::execute`] leaves with `operations`
/// as they are, in the sequential frame. An error names the first of the operations of
/// `operations` that the failing step stands for.
///
/// # Errors
///
/// [`Error`] as [`crate::execute`] gives, and [`Error::FrameUnsupported`].
pub fn execute_planned(
    workbook: &mut Workbook,
    operations: &[Operation],
    frame: Frame,
    caches: Caches,
    now: Clock,
) -> Result<Stats, Error> {
    execute_planned_in(
        workbook,
        operations,
        frame,
        caches,
        now,
        &Clipboard::global(),
        &mut Selection::new(),
    )
}

/// Like [`execute_planned`], with the clipboard and the selection of the caller.
///
/// # Errors
///
/// The same as [`execute_planned`].
pub fn execute_planned_in(
    workbook: &mut Workbook,
    operations: &[Operation],
    frame: Frame,
    caches: Caches,
    now: Clock,
    clipboard: &Clipboard,
    selection: &mut Selection,
) -> Result<Stats, Error> {
    let plan = optimize(workbook, operations, frame, caches)?;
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
