//! What an operation points at: a sheet, columns, rows, cells or a defined name.

use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, Workbook};

use crate::Error;
use crate::names::rectangle_of;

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

/// The sheet and the corners, in order, of the rectangle that `reference` covers; `None` when it
/// covers no cell.
pub(crate) fn rectangle(
    reference: &Reference,
) -> Result<Option<(String, CellPos, CellPos)>, Error> {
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
        Reference::Sheet(sheet) => Ok(corners(
            &sheet.sheet,
            CellPos { row: 0, col: 0 },
            CellPos {
                row: MAX_ROWS - 1,
                col: MAX_COLS - 1,
            },
        )),
        Reference::Columns(columns) if columns.count > 0 => Ok(corners(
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
        )),
        Reference::Rows(rows) if rows.count > 0 => Ok(corners(
            &rows.sheet,
            CellPos {
                row: rows.first,
                col: 0,
            },
            CellPos {
                row: rows.first.saturating_add(rows.count - 1).min(MAX_ROWS - 1),
                col: MAX_COLS - 1,
            },
        )),
        Reference::Columns(_) | Reference::Rows(_) => Ok(None),
        Reference::Cells(cells) => Ok(corners(&cells.sheet, cells.first, cells.last)),
        Reference::Name(_) => Err(Error::UnsupportedReference),
    }
}

/// Like [`rectangle`], and a defined name is the range that it points at.
pub(crate) fn located(
    workbook: &Workbook,
    reference: &Reference,
) -> Result<Option<(String, CellPos, CellPos)>, Error> {
    match reference {
        Reference::Name(name) => rectangle_of(workbook, name).map(Some),
        other => rectangle(other),
    }
}

/// Confirms that the sheet a reference names is in `workbook`; a defined name has no sheet to
/// confirm.
pub(crate) fn check_sheet(workbook: &Workbook, reference: &Reference) -> Result<(), Error> {
    let sheet = match reference {
        Reference::Sheet(reference) => &reference.sheet,
        Reference::Columns(reference) => &reference.sheet,
        Reference::Rows(reference) => &reference.sheet,
        Reference::Cells(reference) => &reference.sheet,
        Reference::Name(_) => return Ok(()),
    };
    workbook
        .sheet(sheet)
        .map(|_| ())
        .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))
}

/// The rectangles that `scope` covers, in the order it is given, or the one that `target` covers
/// when there is no scope; a reference that covers no cell has none. Every sheet they name has to
/// be in `workbook`.
pub(crate) fn regions(
    workbook: &Workbook,
    target: &Reference,
    scope: Option<&[Reference]>,
) -> Result<Vec<(String, CellPos, CellPos)>, Error> {
    let references = match scope {
        Some(selection) => selection,
        None => std::slice::from_ref(target),
    };
    let mut found = Vec::new();
    for reference in references {
        if let Some((sheet, first, last)) = located(workbook, reference)? {
            if workbook.sheet(&sheet).is_none() {
                return Err(Error::NoSuchSheet(sheet));
            }
            found.push((sheet, first, last));
        }
    }
    Ok(found)
}
