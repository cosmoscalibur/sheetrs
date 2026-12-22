//! The tables of a sheet: rectangles with a name whose columns formulas read by their names.

use crate::CellPos;

/// A table and the cells it covers. Deleting and inserting lines moves it.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct Table {
    /// The name that formulas use, unique in the workbook without regard to case.
    pub name: String,
    /// Its first and last cell, the rows of headers and totals included.
    pub area: (CellPos, CellPos),
    /// Whether the first row holds the names of the columns.
    pub header: bool,
    /// Whether the last row holds totals.
    pub totals: bool,
    /// The names of the columns, from the first.
    pub columns: Vec<String>,
}
