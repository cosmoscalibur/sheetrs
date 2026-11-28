//! The cell styles of a workbook, which cells, rows and columns name by their number.

use std::sync::Arc;

/// What a cell style protects in its cells once their sheet is protected.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct CellProtection {
    /// Whether the content of the cell cannot be changed.
    pub locked: bool,
    /// Whether the formula of the cell is kept out of sight.
    pub formula_hidden: bool,
}

impl Default for CellProtection {
    /// The protection of the default style of `LibreOffice`: locked, with the formula shown.
    fn default() -> Self {
        Self {
            locked: true,
            formula_hidden: false,
        }
    }
}

/// A cell style.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct CellStyle {
    /// The code of the number format, as the office shows it.
    pub number_format: Arc<str>,
    pub protection: CellProtection,
}

impl CellStyle {
    /// The style with the number format `code` and the default protection.
    #[must_use]
    pub fn with_format(code: &str) -> Self {
        Self {
            number_format: Arc::from(code),
            protection: CellProtection::default(),
        }
    }
}

impl Default for CellStyle {
    /// The style 0 of a workbook: `General`, with the default protection.
    fn default() -> Self {
        Self::with_format("General")
    }
}
