//! What a sheet says about how it is printed.

use crate::CellPos;

/// The print ranges of a sheet and the rows and columns that each printed page repeats, as ODS
/// holds them on the sheet. A sheet with them, also when they are empty, takes nothing from the
/// names `Excel_BuiltIn_Print_Area` and `Excel_BuiltIn_Print_Titles` of the sheet, which the
/// office leaves as they were when they change. A sheet read from XLSX has none and its names
/// say how it is printed.
#[derive(Debug, Default, Clone, PartialEq, Eq, Hash)]
pub struct PrintSetup {
    /// The first and last cell of each print range.
    pub areas: Vec<(CellPos, CellPos)>,
    /// The first and last repeated row.
    pub title_rows: Option<(u32, u32)>,
    /// The first and last repeated column.
    pub title_columns: Option<(u32, u32)>,
}
