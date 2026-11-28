//! The conditional formats of a sheet: rules that give cells a style when a condition holds.

use crate::CellPos;

/// What a condition of a conditional format tests: the operators of `ConditionFormatOperator` of
/// `LibreOffice`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ConditionOperator {
    /// The value equals the first formula.
    Equal,
    Less,
    Greater,
    LessEqual,
    GreaterEqual,
    NotEqual,
    /// The value is between the two formulas, both included.
    Between,
    NotBetween,
    /// The value is in another cell of the areas too.
    Duplicate,
    /// The value is in no other cell of the areas.
    Unique,
    /// The value is one of the greatest, as many as the first formula says.
    TopElements,
    BottomElements,
    /// The value is in the greatest part of the values, by the percentage the first formula says.
    TopPercent,
    BottomPercent,
    AboveAverage,
    BelowAverage,
    AboveEqualAverage,
    BelowEqualAverage,
    /// The value is an error.
    Error,
    NoError,
    /// The text starts with the first formula.
    BeginsWith,
    EndsWith,
    Contains,
    NotContains,
    /// The first formula is true for the cell.
    Expression,
}

/// An entry of a conditional format.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum ConditionalEntry {
    /// A condition that gives the cells a style. The formulas are bodies, without `=` or `of:=`,
    /// in the grammar of the formulas of the workbook it was read from, relative to the first cell
    /// of the areas (the base cell of ODS, which the office writes as that cell); the ones the
    /// operator does not use are empty.
    Condition {
        operator: ConditionOperator,
        first: String,
        second: String,
    },
    /// A scale of colors over the values of the areas.
    ColorScale,
    /// A bar in each cell, by its value.
    DataBar,
    /// An icon in each cell, by its value.
    IconSet,
    /// A test of the date of the cell against the date of the calculation (yesterday, this
    /// month...).
    Date,
}

/// A conditional format: its entries, in the order they are tested, over the rectangles of a sheet.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct ConditionalFormat {
    /// The first and last cell of each rectangle; it may be empty when the file names none.
    pub areas: Vec<(CellPos, CellPos)>,
    pub entries: Vec<ConditionalEntry>,
}
