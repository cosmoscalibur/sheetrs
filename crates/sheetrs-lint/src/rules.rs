//! The rules, by the part of the workbook that they read.

mod complexity;
mod settings;
mod sheets;

use crate::Rule;

/// Every rule, in the order of their identifiers.
#[must_use]
pub fn all() -> Vec<Box<dyn Rule>> {
    vec![
        Box::new(sheets::ExcessiveSheetCount),
        Box::new(complexity::FormulaComplexity),
        Box::new(sheets::EmptySheet),
        Box::new(sheets::NonDescriptiveSheetName),
        Box::new(sheets::HiddenSheet),
        Box::new(settings::DateSystem1904),
        Box::new(settings::Macros),
    ]
}
