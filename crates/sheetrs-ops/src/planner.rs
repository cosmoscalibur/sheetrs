//! The planner of a run: it fuses the operations of a plan, with a rule only where the workbook it
//! leaves is the one that applying the operations one after the other leaves, and keeps the order
//! everywhere else. An operation that no rule moves is a boundary of the pipeline: nothing fuses
//! across it.
//!
//! Applying the operations one after the other is [`crate::execute_in_order_in`]: it is the
//! reference that every rule is checked against, and `docs/specs/ops/planner.md` lists the rules
//! and the tests that cover them.

use std::collections::HashMap;

use sheetrs_calc::Dependencies;
use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, Workbook};

use crate::axis::{AxisMap, Run, merged};
use crate::lines::Axis;
use crate::{Operation, Reference};

/// A plan that gives the workbook the same result as another, and where each of its operations
/// came from.
#[derive(Debug, Clone, PartialEq)]
pub struct Plan {
    operations: Vec<Operation>,
    sources: Vec<Vec<usize>>,
}

impl Plan {
    /// The operations to run, in order.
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

/// `runs` as the lines an operation names; `None` when one does not fit the numbers of lines of
/// a sheet.
fn narrow(runs: &[Run]) -> Option<Vec<(u32, u32)>> {
    runs.iter()
        .map(|(first, count)| Some((u32::try_from(*first).ok()?, u32::try_from(*count).ok()?)))
        .collect()
}

/// The deletion of `runs`, as the simplest operation that does it.
fn delete_op(sheet: &str, axis: Axis, runs: &[Run]) -> Option<Operation> {
    let sheet = sheet.to_owned();
    let narrowed = narrow(runs)?;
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

fn visibility_op(sheet: &str, axis: Axis, hide: bool, runs: &[Run]) -> Option<Operation> {
    let (sheet, runs) = (sheet.to_owned(), narrow(runs)?);
    Some(match (axis, hide) {
        (Axis::Rows, true) => Operation::HideRows { sheet, runs },
        (Axis::Rows, false) => Operation::ShowRows { sheet, runs },
        (Axis::Columns, true) => Operation::HideColumns { sheet, runs },
        (Axis::Columns, false) => Operation::ShowColumns { sheet, runs },
    })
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
    /// Empties the cells of a sheet.
    Clear(&'a str),
    /// Calculates.
    Calc,
    /// None of the others: no rule moves anything past it.
    Other,
}

/// Whether two names are of the same sheet: sheet names are compared without regard to case.
fn same_sheet(a: &str, b: &str) -> bool {
    a.to_lowercase() == b.to_lowercase()
}

/// Whether two operations of these classes leave the same workbook in either order. `Select` and
/// `Find` are of no class: a selection is valid only for the operation that follows it, so no
/// operation crosses them.
fn commute(a: &Class<'_>, b: &Class<'_>) -> bool {
    use Class::{Calc, Clear, Hide, Lines};
    match (a, b) {
        (Lines(x, _), Lines(y, _) | Clear(y)) | (Clear(y), Lines(x, _)) => !same_sheet(x, y),
        (Lines(x, left), Hide(y, right)) | (Hide(y, right), Lines(x, left)) => {
            !same_sheet(x, y) || left != right
        }
        (Hide(x, left), Hide(y, right)) => !same_sheet(x, y) || left != right,
        (Hide(_, Axis::Columns), Clear(_) | Calc) | (Clear(_) | Calc, Hide(_, Axis::Columns)) => {
            true
        }
        _ => false,
    }
}

/// The sheet and the rectangles that a conversion to values converts.
fn conversion(op: &Operation) -> Option<(&str, Vec<(CellPos, CellPos)>)> {
    match op {
        Operation::ToValues { sheet, first, last } => Some((sheet, vec![(*first, *last)])),
        Operation::ToValuesRanges { sheet, ranges } => Some((sheet, ranges.clone())),
        _ => None,
    }
}

/// The rectangles from their first and last cells, as runs of rows and of columns.
fn rectangles(ranges: &[(CellPos, CellPos)]) -> Vec<(Run, Run)> {
    let run = |x: u32, y: u32| (u64::from(x.min(y)), u64::from(x.abs_diff(y)) + 1);
    ranges
        .iter()
        .map(|(from, to)| (run(from.row, to.row), run(from.col, to.col)))
        .collect()
}

/// Whether two rectangles share a cell.
fn overlaps((a_rows, a_columns): (Run, Run), (b_rows, b_columns): (Run, Run)) -> bool {
    a_rows.0 < b_rows.0 + b_rows.1
        && b_rows.0 < a_rows.0 + a_rows.1
        && a_columns.0 < b_columns.0 + b_columns.1
        && b_columns.0 < a_columns.0 + a_columns.1
}

/// What the cells that a `ToValues` converts depend on, in the coordinates of the workbook as it
/// was read.
struct Cone {
    areas: Vec<sheetrs_formula::Resolved>,
    opaque: bool,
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
    /// Whether some formula depends on which rows are hidden, once known.
    hidden_readers: Option<bool>,
}

impl<'a> Planner<'a> {
    fn new(workbook: &'a Workbook) -> Self {
        Self {
            hidden_readers: None,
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

    /// Whether the deletions `first` and then `second` of lines of a sheet, the first at the place
    /// `at` of the output, can be one deletion without the sheet's array formulas telling them
    /// apart: running them in order, each array formula is either missed or wholly covered by the
    /// deletion that reaches it, and a deletion that cuts one fails. Fused, the lines of both
    /// would cover an array formula that neither covers alone, and succeed.
    fn arrays_allow(
        &self,
        sheet: &str,
        axis: Axis,
        first: &[Run],
        second: &[Run],
        at: usize,
    ) -> bool {
        let Some(view) = self.workbook.sheet(sheet) else {
            return true;
        };
        if view.array_areas().is_empty() {
            return true;
        }
        let mut map = self
            .replay(at)
            .remove(&(sheet.to_owned(), axis))
            .unwrap_or_else(AxisMap::new);
        let mut removed = |runs: &[Run]| {
            let mut gone = Vec::new();
            for run in runs.iter().rev() {
                gone.extend(map.delete(*run));
            }
            merged(gone)
        };
        let (by_first, by_second) = (removed(first), removed(second));
        let touches = |runs: &[Run], (low, high): (u64, u64)| {
            runs.iter()
                .any(|(start, count)| low < start + count && *start <= high)
        };
        let covers = |runs: &[Run], (low, high): (u64, u64)| {
            runs.iter()
                .any(|(start, count)| *start <= low && high < start + count)
        };
        view.array_areas().iter().all(|(a, b)| {
            let span = match axis {
                Axis::Rows => (u64::from(a.row), u64::from(b.row)),
                Axis::Columns => (u64::from(a.col), u64::from(b.col)),
            };
            if touches(&by_first, span) {
                covers(&by_first, span)
            } else {
                !touches(&by_second, span) || covers(&by_second, span)
            }
        })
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

    /// Whether the workbook calculates circular formulas by iterating them.
    fn iterates(&self) -> bool {
        self.workbook.config().iteration.enabled
    }

    /// Whether two operations leave the same workbook in either order: the classes say so.
    fn commutes(&mut self, a: &Operation, b: &Operation) -> bool {
        let (left, right) = (self.class(a), self.class(b));
        if !commute(&left, &right) {
            return false;
        }
        // Hiding or showing rows marks stale the formulas that depend on which rows are hidden,
        // found in the workbook as it is at that place, so it keeps its place among the
        // operations that change where the formulas read and among other hiding of rows
        // whenever some formula depends on hidden rows.
        let hides_rows = |class: &Class<'_>| matches!(class, Class::Hide(_, Axis::Rows));
        let moves_reads =
            |class: &Class<'_>| matches!(class, Class::Lines(..)) || hides_rows(class);
        if ((hides_rows(&left) && moves_reads(&right))
            || (hides_rows(&right) && moves_reads(&left)))
            && self.hiding_matters()
        {
            return false;
        }
        true
    }

    /// Whether some formula of the workbook depends on which rows are hidden, or the planner
    /// cannot tell because the plan has written formulas.
    fn hiding_matters(&mut self) -> bool {
        if !self.unchanged_shape {
            return true;
        }
        let workbook = self.workbook;
        *self.hidden_readers.get_or_insert_with(|| {
            !sheetrs_calc::formulas_that_read_rows(workbook, true, true).is_empty()
        })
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
                | Operation::ToValuesRanges { .. }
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
    fn fuse(&mut self, a: &Operation, b: &Operation, at: usize) -> Option<Vec<Operation>> {
        if let (Some(first), Some(second)) = (deleted(a), deleted(b))
            && first.0 == second.0
            && first.1 == second.1
            && self.unchanged_shape
            && self.known(first.0)
            && first.2.iter().chain(&second.2).all(|(_, count)| *count > 0)
            && self.arrays_allow(first.0, first.1, &first.2, &second.2, at)
        {
            return Self::fuse_deletions(first.0, first.1, &first.2, &second.2);
        }
        if let (Some(first), Some(second)) = (visibility(a), visibility(b))
            && first.sheet == second.sheet
            && first.axis == second.axis
            && self.known(first.sheet)
            // Hiding and then showing, or the other way, may change the hidden rows in between
            // and back, which marks stale the formulas that depend on them; the fused operations
            // may change nothing and mark none.
            && (first.hide == second.hide || first.axis == Axis::Columns || !self.hiding_matters())
        {
            return Self::fuse_visibility(&first, &second);
        }
        if let (Some((left, first)), Some((right, second))) = (conversion(a), conversion(b))
            && left == right
        {
            return self.fuse_conversions(left, &first, &second, at);
        }
        match (a, b) {
            (Operation::Select { references: left }, Operation::Select { references: right }) => {
                let mut all = left.clone();
                all.extend(right.iter().cloned());
                Some(vec![Operation::Select { references: all }])
            }
            // A second calculation leaves what the first one does only where passes do not
            // change each other's start: with iteration on, the values of a loop that one pass
            // leaves are where the next one starts from.
            (
                Operation::Calculate { .. },
                Operation::Calculate { .. } | Operation::CalculateAll { .. },
            )
            | (Operation::CalculateAll { .. }, Operation::CalculateAll { .. })
                if !self.iterates() =>
            {
                Some(vec![b.clone()])
            }
            _ => None,
        }
    }

    /// The conversion that two conversions to values of rectangles of a sheet make, when running
    /// them one after the other leaves what the one conversion leaves. In order, a calculation
    /// runs between them, which calculates again the formulas that read the cells of the first
    /// before the second converts what it holds. That changes nothing in the cells of the second
    /// when none of their formulas depends, directly or through other formulas, on the cells of
    /// the first, which the dependencies of the workbook tell; an array formula that either
    /// conversion reaches, which the first dissolves before the second looks at it, and a
    /// workbook that iterates its loops, where each pass starts from the last, keep the order.
    fn fuse_conversions(
        &mut self,
        sheet: &str,
        first: &[(CellPos, CellPos)],
        second: &[(CellPos, CellPos)],
        at: usize,
    ) -> Option<Vec<Operation>> {
        if self.iterates() || !self.unchanged_shape || self.pure_prefix() <= at {
            return None;
        }
        let index = self.sheet_index(sheet)?;
        let (earlier, later) = (rectangles(first), rectangles(second));
        let mut before: Vec<(Run, Run)> = Vec::new();
        for rectangle in &earlier {
            before.extend(self.original_rectangles(sheet, *rectangle, at)?);
        }
        let mut every = before.clone();
        for rectangle in &later {
            every.extend(self.original_rectangles(sheet, *rectangle, at)?);
        }
        let view = self.workbook.sheet(sheet)?;
        let cut = view.array_areas().iter().any(|(from, to)| {
            let area = (
                (u64::from(from.row), u64::from(to.row - from.row) + 1),
                (u64::from(from.col), u64::from(to.col - from.col) + 1),
            );
            every.iter().any(|found| overlaps(*found, area))
        });
        if cut {
            return None;
        }
        for rectangle in &later {
            let cone = self.compute_cone(sheet, rectangle.0, rectangle.1, at)?;
            let reads_first = cone.opaque
                || cone.areas.iter().any(|area| {
                    let read = (
                        (
                            u64::from(area.rows.0),
                            u64::from(area.rows.1 - area.rows.0) + 1,
                        ),
                        (
                            u64::from(area.columns.0),
                            u64::from(area.columns.1 - area.columns.0) + 1,
                        ),
                    );
                    area.sheets.0 <= index
                        && index <= area.sheets.1
                        && before.iter().any(|found| overlaps(read, *found))
                });
            if reads_first {
                return None;
            }
        }
        // The rectangles stay apart: converting a rectangle flags the formulas that read any of
        // its cells, but only when some of its own formulas became values, so the union of two
        // rectangles would flag the readers of the cells of one that held no formula.
        let ranges = first.iter().chain(second).copied().collect();
        Some(vec![Operation::ToValuesRanges {
            sheet: sheet.to_owned(),
            ranges,
        }])
    }

    /// The rectangles of the workbook as it was read that the rectangle `(rows, columns)` of the
    /// output at the place `at` holds; `None` when it holds a line that the plan inserted.
    fn original_rectangles(
        &self,
        sheet: &str,
        (rows, columns): (Run, Run),
        at: usize,
    ) -> Option<Vec<(Run, Run)>> {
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
        Some(
            row_runs
                .iter()
                .flat_map(|row| column_runs.iter().map(move |column| (*row, *column)))
                .collect(),
        )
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
            return Some(vec![visibility_op(sheet, axis, first.hide, &all)?]);
        }
        // The first leaves some lines as the second does not, so they keep the state of the
        // first; the second sets its own.
        let kept = subtract(&before, &after);
        let mut result = Vec::new();
        if second.hide {
            if !kept.is_empty() {
                result.push(visibility_op(sheet, axis, false, &kept)?);
            }
            result.push(visibility_op(sheet, axis, true, &after)?);
        } else {
            result.push(visibility_op(sheet, axis, false, &after)?);
            if !kept.is_empty() {
                result.push(visibility_op(sheet, axis, true, &kept)?);
            }
        }
        Some(result)
    }

    /// Puts `item` in the output: joined to an earlier operation when they fuse and everything
    /// between them commutes with it, and after the last one it cannot pass otherwise.
    fn place(&mut self, item: Item) {
        let mut at = self.out.len();
        while at > 0 {
            let earlier = self.out[at - 1].op.clone();
            if let Some(fused) = self.fuse(&earlier, &item.op, at - 1) {
                let mut sources = self.out[at - 1].sources.clone();
                sources.extend(item.sources.iter().copied());
                let items = fused.into_iter().map(|op| Item {
                    op,
                    sources: sources.clone(),
                });
                self.out.splice(at - 1..at, items);
                return;
            }
            if self.commutes(&earlier, &item.op) {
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
            match &item.op {
                Operation::AddRows {
                    sheet,
                    first,
                    count,
                } => maps
                    .entry((sheet.clone(), Axis::Rows))
                    .or_insert_with(AxisMap::new)
                    .insert(u64::from(*first), u64::from(*count)),
                Operation::AddColumns {
                    sheet,
                    first,
                    count,
                } => maps
                    .entry((sheet.clone(), Axis::Columns))
                    .or_insert_with(AxisMap::new)
                    .insert(u64::from(*first), u64::from(*count)),
                _ => {}
            }
        }
        maps
    }
    /// What the formulas of the rectangle depend on, in the coordinates of the workbook as it was
    /// read. It is opaque when the rectangle holds a line that the plan inserted.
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
                found.areas.extend(cone.areas);
            }
        }
        Some(found)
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

/// The plan that gives `workbook` the result that running `operations` in order does: deletions
/// of the same sheet fuse into one, conversions to values of the same sheet fuse when no formula of
/// one depends on the cells of the other, and hiding and showing of the same lines fuse. The
/// operations that no rule names (a selection, a search, an insertion, a paste, a change of
/// names or sheets) keep their place and nothing fuses across them.
#[must_use]
pub fn optimize(workbook: &Workbook, operations: &[Operation]) -> Plan {
    let mut planner = Planner::new(workbook);
    for (source, op) in operations.iter().cloned().enumerate() {
        planner.place(Item {
            op,
            sources: vec![source],
        });
    }
    let (operations, sources) = planner
        .out
        .into_iter()
        .map(|item| (item.op, item.sources))
        .unzip();
    Plan {
        operations,
        sources,
    }
}
