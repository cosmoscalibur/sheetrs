//! What an operation points at: a sheet, columns, rows, cells or a defined name, and the
//! expressions that give references.
//!
//! Every reference has a kind, and the kind decides which operations take it (see the table in
//! `docs/specs/ops/references.md`). `select`, `find` and `offset` are not kinds of their own: they
//! are methods that return references and change nothing in the workbook. `find` narrows a
//! reference to the cells that hold a text; `select` widens it to its sheet, its columns or its
//! rows; `offset` moves it by a number of rows and columns.

use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, Workbook};

use crate::names::rectangle_of;
use crate::{Error, Search, find};

/// A whole sheet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SheetRef {
    /// The name of the sheet.
    pub sheet: String,
}

/// `count` columns from `first` (from zero) in a sheet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ColumnsRef {
    /// The name of the sheet.
    pub sheet: String,
    /// The first column.
    pub first: u32,
    /// How many columns.
    pub count: u32,
}

/// `count` rows from `first` (from zero) in a sheet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RowsRef {
    /// The name of the sheet.
    pub sheet: String,
    /// The first row.
    pub first: u32,
    /// How many rows.
    pub count: u32,
}

/// The rectangle of cells from `first` to `last` in a sheet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CellsRef {
    /// The name of the sheet.
    pub sheet: String,
    /// The top left cell.
    pub first: CellPos,
    /// The bottom right cell.
    pub last: CellPos,
}

/// A defined name, global or scoped to a sheet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NameRef {
    /// The name.
    pub name: String,
    /// The sheet that scopes the name; `None` for a global name.
    pub sheet: Option<String>,
}

/// Anything an operation can point at.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Reference {
    /// A whole sheet.
    Sheet(SheetRef),
    /// Whole columns.
    Columns(ColumnsRef),
    /// Whole rows.
    Rows(RowsRef),
    /// A rectangle of cells.
    Cells(CellsRef),
    /// A defined name.
    Name(NameRef),
}

macro_rules! reference_from {
    ($($type:ident => $variant:ident),+ $(,)?) => {$(
        impl From<$type> for Reference {
            fn from(reference: $type) -> Self {
                Self::$variant(reference)
            }
        }
    )+};
}

reference_from!(
    SheetRef => Sheet,
    ColumnsRef => Columns,
    RowsRef => Rows,
    CellsRef => Cells,
    NameRef => Name,
);

impl Reference {
    /// The name of the kind of reference, as an error gives it.
    #[must_use]
    pub fn kind(&self) -> &'static str {
        match self {
            Self::Sheet(_) => "sheet",
            Self::Columns(_) => "columns",
            Self::Rows(_) => "rows",
            Self::Cells(_) => "cells",
            Self::Name(_) => "name",
        }
    }
}

/// The part of a reference that [`select`] returns.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Part {
    /// The reference to the sheet.
    Sheet,
    /// The reference to the columns that the reference spans.
    Columns,
    /// The reference to the rows that the reference spans.
    Rows,
}

/// The part `part` of `of`: its sheet, the columns it spans or the rows it spans. A reference
/// spans every row of its columns and every column of its rows, and a sheet spans all of both. A
/// defined name is the range that it points at.
///
/// # Errors
///
/// For a defined name, [`Error::NoSuchName`] when it is not defined and [`Error::NotARange`] when
/// it does not point at a range.
pub fn select(workbook: &Workbook, of: &Reference, part: Part) -> Result<Reference, Error> {
    match of {
        Reference::Name(name) => {
            let (sheet, first, last) = rectangle_of(workbook, name)?;
            Ok(part_of(
                &Reference::Cells(CellsRef { sheet, first, last }),
                part,
            ))
        }
        other => Ok(part_of(other, part)),
    }
}

/// The part `part` of a reference that is not a defined name.
fn part_of(of: &Reference, part: Part) -> Reference {
    let sheet = match of {
        Reference::Sheet(found) => &found.sheet,
        Reference::Columns(found) => &found.sheet,
        Reference::Rows(found) => &found.sheet,
        Reference::Cells(found) => &found.sheet,
        Reference::Name(_) => unreachable!("a defined name has no sheet without the workbook"),
    }
    .clone();
    match part {
        Part::Sheet => SheetRef { sheet }.into(),
        Part::Columns => match of {
            Reference::Columns(found) => found.clone().into(),
            Reference::Cells(found) => ColumnsRef {
                sheet,
                first: found.first.col.min(found.last.col),
                count: found.first.col.abs_diff(found.last.col) + 1,
            }
            .into(),
            _ => ColumnsRef {
                sheet,
                first: 0,
                count: MAX_COLS,
            }
            .into(),
        },
        Part::Rows => match of {
            Reference::Rows(found) => found.clone().into(),
            Reference::Cells(found) => RowsRef {
                sheet,
                first: found.first.row.min(found.last.row),
                count: found.first.row.abs_diff(found.last.row) + 1,
            }
            .into(),
            _ => RowsRef {
                sheet,
                first: 0,
                count: MAX_ROWS,
            }
            .into(),
        },
    }
}

/// The reference `of` moved `rows` down and `columns` to the right (up and to the left when
/// negative), with the same size. Columns move only sideways and rows only down or up, since they
/// span all of the other lines; a defined name moves the range it points at.
///
/// # Errors
///
/// [`Error::UnsupportedReference`] for a sheet, which has nowhere to move,
/// [`Error::OffsetOutOfRange`] when the result leaves the sheet or when columns move down or rows
/// move sideways, and for a defined name [`Error::NoSuchName`] and [`Error::NotARange`].
pub fn offset(
    workbook: &Workbook,
    of: &Reference,
    rows: i64,
    columns: i64,
) -> Result<Reference, Error> {
    match of {
        Reference::Name(name) => {
            let (sheet, first, last) = rectangle_of(workbook, name)?;
            moved(
                &Reference::Cells(CellsRef { sheet, first, last }),
                rows,
                columns,
            )
        }
        Reference::Sheet(_) => {
            return Err(Error::UnsupportedReference {
                operation: "offset",
                kind: "sheet",
            });
        }
        other => moved(other, rows, columns),
    }
    .ok_or(Error::OffsetOutOfRange)
}

/// `of` moved, as [`offset`] says, for a reference that is not a defined name; `None` when it
/// leaves the sheet or cannot move that way.
fn moved(of: &Reference, rows: i64, columns: i64) -> Option<Reference> {
    let shift = |position: u32, by: i64, limit: u32| {
        u32::try_from(i64::from(position).checked_add(by)?)
            .ok()
            .filter(|moved| *moved < limit)
    };
    match of {
        Reference::Cells(found) => Some(
            CellsRef {
                sheet: found.sheet.clone(),
                first: CellPos {
                    row: shift(found.first.row, rows, MAX_ROWS)?,
                    col: shift(found.first.col, columns, MAX_COLS)?,
                },
                last: CellPos {
                    row: shift(found.last.row, rows, MAX_ROWS)?,
                    col: shift(found.last.col, columns, MAX_COLS)?,
                },
            }
            .into(),
        ),
        Reference::Columns(found) if rows == 0 => {
            let first = shift(found.first, columns, MAX_COLS)?;
            shift(first, i64::from(found.count.saturating_sub(1)), MAX_COLS)?;
            Some(
                ColumnsRef {
                    sheet: found.sheet.clone(),
                    first,
                    count: found.count,
                }
                .into(),
            )
        }
        Reference::Rows(found) if columns == 0 => {
            let first = shift(found.first, rows, MAX_ROWS)?;
            shift(first, i64::from(found.count.saturating_sub(1)), MAX_ROWS)?;
            Some(
                RowsRef {
                    sheet: found.sheet.clone(),
                    first,
                    count: found.count,
                }
                .into(),
            )
        }
        _ => None,
    }
}

/// An expression that gives references, which an operation acts on, in the order they come.
///
/// A literal reference and an extension (`Many`) need nothing but themselves; [`Refs::Select`]
/// and [`Refs::Offset`] of those too, unless the offset leaves the sheet or moves a sheet or a
/// defined name, which [`Refs::literal`] leaves to the run. [`Refs::Find`] reads the calculated cells of the workbook when the operation
/// runs, so what it gives is what the workbook holds at that place of a plan.
#[derive(Debug, Clone, PartialEq)]
pub enum Refs {
    /// One reference.
    One(Reference),
    /// The references of each expression, one after the other: an extension.
    Many(Vec<Refs>),
    /// A part of every reference that `of` gives.
    Select {
        /// What is taken of each reference.
        part: Part,
        /// The references it is taken of.
        of: Box<Refs>,
    },
    /// Every reference that `of` gives, moved `rows` down and `columns` to the right.
    Offset {
        /// Rows down (up when negative).
        rows: i64,
        /// Columns to the right (to the left when negative).
        columns: i64,
        /// The references that move.
        of: Box<Refs>,
    },
    /// The cells that hold the text `search` looks for, in the cells that `within` covers.
    Find {
        /// Where to look, in the order the references come.
        within: Box<Refs>,
        /// The text and how to match it.
        search: Search,
    },
}

impl<T: Into<Reference>> From<T> for Refs {
    fn from(reference: T) -> Self {
        Self::One(reference.into())
    }
}

impl Refs {
    /// The expression that gives `references`: the reference itself when there is one, and an
    /// extension otherwise.
    #[must_use]
    pub fn of(mut references: Vec<Reference>) -> Self {
        if references.len() == 1 {
            Self::One(references.remove(0))
        } else {
            Self::Many(references.into_iter().map(Self::One).collect())
        }
    }

    /// A part of every reference of `of`.
    #[must_use]
    pub fn select(part: Part, of: impl Into<Refs>) -> Self {
        Self::Select {
            part,
            of: Box::new(of.into()),
        }
    }

    /// Every reference of `of` moved `rows` down and `columns` to the right.
    #[must_use]
    pub fn offset(rows: i64, columns: i64, of: impl Into<Refs>) -> Self {
        Self::Offset {
            rows,
            columns,
            of: Box::new(of.into()),
        }
    }

    /// The cells that hold `search` in the cells that `within` covers.
    #[must_use]
    pub fn find(within: impl Into<Refs>, search: Search) -> Self {
        Self::Find {
            within: Box::new(within.into()),
            search,
        }
    }

    /// Whether a [`Refs::Find`] is part of the expression, which reads the calculated cells.
    #[must_use]
    pub fn finds(&self) -> bool {
        match self {
            Self::One(_) => false,
            Self::Many(all) => all.iter().any(Self::finds),
            Self::Select { of, .. } | Self::Offset { of, .. } => of.finds(),
            Self::Find { .. } => true,
        }
    }

    /// The references that the expression names without reading the workbook, a defined name
    /// among them as the name it is: those of literals and extensions. `None` when it takes a part
    /// of a reference or searches, whose result depends on what a name points at or what the
    /// workbook holds.
    #[must_use]
    pub fn mentioned(&self) -> Option<Vec<Reference>> {
        match self {
            Self::One(reference) => Some(vec![reference.clone()]),
            Self::Many(all) => {
                let mut references = Vec::new();
                for each in all {
                    references.extend(each.mentioned()?);
                }
                Some(references)
            }
            Self::Select { .. } | Self::Offset { .. } | Self::Find { .. } => None,
        }
    }

    /// The references that the expression gives when it needs nothing of the workbook: those
    /// of literals, extensions and parts of them. `None` when it reads the workbook, as a
    /// [`Refs::Find`] or a defined name does.
    #[must_use]
    pub fn literal(&self) -> Option<Vec<Reference>> {
        match self {
            Self::One(Reference::Name(_)) | Self::Find { .. } => None,
            Self::One(reference) => Some(vec![reference.clone()]),
            Self::Many(all) => {
                let mut references = Vec::new();
                for each in all {
                    references.extend(each.literal()?);
                }
                Some(references)
            }
            Self::Select { part, of } => of
                .literal()?
                .iter()
                .map(|reference| Some(part_of(reference, *part)))
                .collect(),
            Self::Offset { rows, columns, of } => of
                .literal()?
                .iter()
                .map(|reference| moved(reference, *rows, *columns))
                .collect(),
        }
    }

    /// The references that the expression gives in `workbook`, in order.
    ///
    /// # Errors
    ///
    /// For a defined name, [`Error::NoSuchName`] when it is not defined and [`Error::NotARange`]
    /// when it does not point at a range, and [`Error::NoSuchSheet`] when a search looks in a
    /// sheet that is not there. The sheets of the references that come back are checked by the
    /// operation that acts on them.
    pub fn resolve(&self, workbook: &Workbook) -> Result<Vec<Reference>, Error> {
        let references = match self {
            Self::One(reference) => vec![reference.clone()],
            Self::Many(all) => {
                let mut references = Vec::new();
                for each in all {
                    references.extend(each.resolve(workbook)?);
                }
                references
            }
            Self::Select { part, of } => of
                .resolve(workbook)?
                .iter()
                .map(|reference| select(workbook, reference, *part))
                .collect::<Result<_, _>>()?,
            Self::Offset { rows, columns, of } => of
                .resolve(workbook)?
                .iter()
                .map(|reference| offset(workbook, reference, *rows, *columns))
                .collect::<Result<_, _>>()?,
            Self::Find { within, search } => {
                let within = within.resolve(workbook)?;
                find(workbook, &within, search)?
                    .into_iter()
                    .map(Reference::from)
                    .collect()
            }
        };
        Ok(references)
    }
}

/// The sheet and the corners, in order, of the rectangle that `reference` covers; `None` when it
/// covers no cell.
fn rectangle(reference: &Reference) -> Option<(String, CellPos, CellPos)> {
    let corners = |sheet: &str, first: CellPos, last: CellPos| {
        Some((
            sheet.to_owned(),
            CellPos {
                row: first.row.min(last.row),
                col: first.col.min(last.col),
            },
            CellPos {
                row: first.row.max(last.row),
                col: first.col.max(last.col),
            },
        ))
    };
    match reference {
        Reference::Sheet(sheet) => corners(
            &sheet.sheet,
            CellPos { row: 0, col: 0 },
            CellPos {
                row: MAX_ROWS - 1,
                col: MAX_COLS - 1,
            },
        ),
        Reference::Columns(columns) if columns.count > 0 => corners(
            &columns.sheet,
            CellPos {
                row: 0,
                col: columns.first,
            },
            CellPos {
                row: MAX_ROWS - 1,
                col: columns
                    .first
                    .saturating_add(columns.count - 1)
                    .min(MAX_COLS - 1),
            },
        ),
        Reference::Rows(rows) if rows.count > 0 => corners(
            &rows.sheet,
            CellPos {
                row: rows.first,
                col: 0,
            },
            CellPos {
                row: rows.first.saturating_add(rows.count - 1).min(MAX_ROWS - 1),
                col: MAX_COLS - 1,
            },
        ),
        Reference::Columns(_) | Reference::Rows(_) => None,
        Reference::Cells(cells) => corners(&cells.sheet, cells.first, cells.last),
        Reference::Name(_) => unreachable!("`located` resolves a defined name first"),
    }
}

/// Like [`rectangle`], and a defined name is the range that it points at.
pub(crate) fn located(
    workbook: &Workbook,
    reference: &Reference,
) -> Result<Option<(String, CellPos, CellPos)>, Error> {
    match reference {
        Reference::Name(name) => rectangle_of(workbook, name).map(Some),
        other => Ok(rectangle(other)),
    }
}

/// The rectangles that `within` covers, in the order it is given; a reference that covers no
/// cell has none. Every sheet they name has to be in `workbook`.
pub(crate) fn regions(
    workbook: &Workbook,
    within: &[Reference],
) -> Result<Vec<(String, CellPos, CellPos)>, Error> {
    let mut found = Vec::new();
    for reference in within {
        if let Some((sheet, first, last)) = located(workbook, reference)? {
            if workbook.sheet(&sheet).is_none() {
                return Err(Error::NoSuchSheet(sheet));
            }
            found.push((sheet, first, last));
        }
    }
    Ok(found)
}
