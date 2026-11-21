//! What an operation points at: a sheet, columns, rows, cells or a defined name.

use sheetrs_core::CellPos;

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
