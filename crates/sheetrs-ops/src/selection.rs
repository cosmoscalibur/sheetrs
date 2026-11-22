//! The references that the operations on a selection act on.

use sheetrs_core::Workbook;

use crate::reference::{check_sheet, located};
use crate::{ColumnsRef, Error, Reference, RowsRef, Search, clear, find, values};

/// The references a plan has selected, in the order they were added, by `Select` or by the cells
/// that `Find` found.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Selection {
    references: Vec<Reference>,
}

impl Selection {
    /// An empty selection.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// The references, in the order they were added.
    #[must_use]
    pub fn references(&self) -> &[Reference] {
        &self.references
    }

    /// Adds `references` after the ones already selected.
    pub fn extend(&mut self, references: impl IntoIterator<Item = Reference>) {
        self.references.extend(references);
    }

    /// Adds `references`, which have to name sheets that are in `workbook`.
    pub(crate) fn select(
        &mut self,
        workbook: &Workbook,
        references: &[Reference],
    ) -> Result<(), Error> {
        for reference in references {
            check_sheet(workbook, reference)?;
        }
        self.extend(references.iter().cloned());
        Ok(())
    }

    /// Adds one reference per cell that [`find`] finds.
    pub(crate) fn find(
        &mut self,
        workbook: &Workbook,
        target: &Reference,
        search: &Search,
        scope: Option<&[Reference]>,
    ) -> Result<(), Error> {
        let found = find(workbook, target, search, scope)?;
        self.extend(found.into_iter().map(Reference::from));
        Ok(())
    }

    /// Empties every reference, after checking all of them, so that one that fails leaves the
    /// workbook as it was.
    pub(crate) fn clear(&self, workbook: &mut Workbook) -> Result<(), Error> {
        let prepared = self
            .references
            .iter()
            .map(|reference| clear::prepare(workbook, reference))
            .collect::<Result<Vec<_>, _>>()?;
        for one in prepared.into_iter().flatten() {
            clear::run(workbook, one)?;
        }
        Ok(())
    }

    /// Replaces the formulas of every reference by their values, after checking all of them.
    pub(crate) fn to_values(&self, workbook: &mut Workbook) -> Result<(), Error> {
        let mut prepared = Vec::new();
        for reference in &self.references {
            if let Some((sheet, first, last)) = located(workbook, reference)? {
                prepared.push(values::prepare(workbook, &sheet, first, last)?);
            }
        }
        for one in prepared {
            values::run(workbook, one, &mut sheetrs_calc::Session::new())?;
        }
        Ok(())
    }

    /// Makes the references to the sheet called `old` name it `new`, as the formulas that read it
    /// do.
    pub(crate) fn after_sheet_rename(&mut self, old: &str, new: &str) {
        let renamed = |sheet: &mut String| {
            if sheet == old {
                new.clone_into(sheet);
            }
        };
        for reference in &mut self.references {
            match reference {
                Reference::Sheet(found) => renamed(&mut found.sheet),
                Reference::Columns(found) => renamed(&mut found.sheet),
                Reference::Rows(found) => renamed(&mut found.sheet),
                Reference::Cells(found) => renamed(&mut found.sheet),
                Reference::Name(found) => {
                    if let Some(sheet) = &mut found.sheet {
                        renamed(sheet);
                    }
                }
            }
        }
    }

    /// Drops the references to the sheet called `deleted`, without regard to case, as the
    /// formulas that read it stop reading it.
    pub(crate) fn after_sheet_deletion(&mut self, deleted: &str) {
        let lowered = deleted.to_lowercase();
        let of_deleted = |sheet: &str| sheet.to_lowercase() == lowered;
        self.references.retain(|reference| match reference {
            Reference::Sheet(found) => !of_deleted(&found.sheet),
            Reference::Columns(found) => !of_deleted(&found.sheet),
            Reference::Rows(found) => !of_deleted(&found.sheet),
            Reference::Cells(found) => !of_deleted(&found.sheet),
            Reference::Name(found) => !found.sheet.as_deref().is_some_and(of_deleted),
        });
    }

    /// Moves the references of cells that a cut took and a paste put in `to_sheet`, `down` rows and
    /// `right` columns away, when they lie inside the block of `from_sheet` that was cut (its first
    /// and last row, then its first and last column); the ones that lie only partly in it stay.
    pub(crate) fn after_cut(
        &mut self,
        from_sheet: &str,
        block: ((u32, u32), (u32, u32)),
        to_sheet: &str,
        (down, right): (i64, i64),
    ) {
        let ((first_row, last_row), (first_col, last_col)) = block;
        let shifted = |index: u32, by: i64| u32::try_from(i64::from(index) + by).ok();
        for reference in &mut self.references {
            let Reference::Cells(cells) = reference else {
                continue;
            };
            let inside = cells.sheet.eq_ignore_ascii_case(from_sheet)
                && cells.first.row >= first_row
                && cells.last.row <= last_row
                && cells.first.col >= first_col
                && cells.last.col <= last_col;
            if !inside {
                continue;
            }
            if let (Some(a_row), Some(b_row), Some(a_col), Some(b_col)) = (
                shifted(cells.first.row, down),
                shifted(cells.last.row, down),
                shifted(cells.first.col, right),
                shifted(cells.last.col, right),
            ) {
                to_sheet.clone_into(&mut cells.sheet);
                (cells.first.row, cells.last.row) = (a_row, b_row);
                (cells.first.col, cells.last.col) = (a_col, b_col);
            }
        }
    }

    /// Moves the references that follow the rows (or the columns) inserted before `first` in
    /// `sheet`: the ones that start at or after `first` move down (or right), and a range that
    /// holds the place of the insertion grows to take in the new lines, as the formulas that read
    /// the cells do.
    pub(crate) fn after_insertion(&mut self, sheet: &str, rows: bool, first: u32, count: u32) {
        let moved = |from: u32, to: u32| {
            (
                if from >= first {
                    from.saturating_add(count)
                } else {
                    from
                },
                if to >= first {
                    to.saturating_add(count)
                } else {
                    to
                },
            )
        };
        for reference in &mut self.references {
            match reference {
                Reference::Cells(cells) if cells.sheet == sheet => {
                    if rows {
                        (cells.first.row, cells.last.row) = moved(cells.first.row, cells.last.row);
                    } else {
                        (cells.first.col, cells.last.col) = moved(cells.first.col, cells.last.col);
                    }
                }
                Reference::Rows(lines) if rows && lines.sheet == sheet => {
                    let (a, b) = moved(
                        lines.first,
                        lines.first.saturating_add(lines.count.max(1) - 1),
                    );
                    (lines.first, lines.count) = (a, b - a + 1);
                }
                Reference::Columns(lines) if !rows && lines.sheet == sheet => {
                    let (a, b) = moved(
                        lines.first,
                        lines.first.saturating_add(lines.count.max(1) - 1),
                    );
                    (lines.first, lines.count) = (a, b - a + 1);
                }
                _ => {}
            }
        }
    }

    /// Moves the references that follow the rows (or the columns) deleted from `first` in
    /// `sheet`, cuts the ones that lose some of them and drops the ones that lose all of them,
    /// as the formulas that read the cells follow.
    pub(crate) fn after_deletion(&mut self, sheet: &str, rows: bool, first: u32, count: u32) {
        let moved = |from: u32, to: u32| shift(from, to, first, count);
        let references = std::mem::take(&mut self.references);
        self.references = references
            .into_iter()
            .filter_map(|reference| match reference {
                Reference::Cells(cells) if cells.sheet == sheet => {
                    let (a, b) = if rows {
                        (cells.first.row, cells.last.row)
                    } else {
                        (cells.first.col, cells.last.col)
                    };
                    let (a, b) = moved(a, b)?;
                    let mut cells = cells;
                    if rows {
                        (cells.first.row, cells.last.row) = (a, b);
                    } else {
                        (cells.first.col, cells.last.col) = (a, b);
                    }
                    Some(Reference::Cells(cells))
                }
                Reference::Rows(lines) if rows && lines.sheet == sheet => {
                    let (a, b) = moved(
                        lines.first,
                        lines.first.saturating_add(lines.count.max(1) - 1),
                    )?;
                    Some(Reference::Rows(RowsRef {
                        first: a,
                        count: b - a + 1,
                        ..lines
                    }))
                }
                Reference::Columns(lines) if !rows && lines.sheet == sheet => {
                    let (a, b) = moved(
                        lines.first,
                        lines.first.saturating_add(lines.count.max(1) - 1),
                    )?;
                    Some(Reference::Columns(ColumnsRef {
                        first: a,
                        count: b - a + 1,
                        ..lines
                    }))
                }
                other => Some(other),
            })
            .collect();
    }
}

/// The span from `a` to `b` after `count` lines were deleted from `first`; `None` when all of it
/// was deleted.
fn shift(a: u32, b: u32, first: u32, count: u32) -> Option<(u32, u32)> {
    let end = first + count - 1;
    if a >= first && b <= end {
        return None;
    }
    let new_a = if a > end { a - count } else { a.min(first) };
    let new_b = if b > end {
        b - count
    } else {
        b.min(first.wrapping_sub(1))
    };
    Some((new_a, new_b))
}
