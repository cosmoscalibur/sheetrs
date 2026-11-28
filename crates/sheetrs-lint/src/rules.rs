//! The rules, by the part of the workbook that they read.

mod calculations;
mod complexity;
mod data;
mod names;
mod settings;
mod sheets;
mod vulnerable;

use crate::Rule;

/// Every rule, in the order of their identifiers.
#[must_use]
pub fn all() -> Vec<Box<dyn Rule>> {
    vec![
        Box::new(sheets::ExcessiveSheetCount),
        Box::new(names::BrokenName),
        Box::new(calculations::DoubleOperator),
        Box::new(complexity::FormulaComplexity),
        Box::new(data::NumberAsText),
        Box::new(data::LongText),
        Box::new(data::UnnecessarySpace),
        Box::new(vulnerable::VolatileFunction),
        Box::new(vulnerable::EmptyStringTest),
        Box::new(sheets::EmptySheet),
        Box::new(sheets::NonDescriptiveSheetName),
        Box::new(sheets::HiddenSheet),
        Box::new(settings::DateSystem1904),
        Box::new(settings::Macros),
    ]
}
