//! The note of a cell, as the model holds it. The notes of an XLSX package stay in its parts.

/// A note of a cell.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct CellNote {
    /// Who wrote it; empty when the file does not say.
    pub author: String,
    /// When it was written, as the file says it; empty when it does not.
    pub date: String,
    /// The text of each of its paragraphs.
    pub paragraphs: Vec<String>,
    /// Whether it is shown without the pointer over its cell.
    pub shown: bool,
}
